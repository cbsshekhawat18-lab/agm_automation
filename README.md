# AGM (Annual General Meeting) Final Set Automation

### 🔒 Your client data never leaves your computer. 100% offline. 100% free.

*Built for CA and CS firms that can't risk client confidentiality: no cloud, no upload, no login, no fee.*

**AGM = Annual General Meeting.** This free app prepares the complete set of AGM documents (the **"AGM Final Set"**) for an **Indian Private Limited Company**. You fill in **one Excel file** and get **one ready-to-review Microsoft Word file**. It takes under a minute, runs on your own computer and needs no internet.

> 🔒 **All your data stays on your computer. Nothing leaves it.**
> The app works fully offline. It never uploads, sends or shares your client data, and has no server, no account and no tracking. You can turn off Wi-Fi and it works the same.
>
> 🆓 **Free for everyone.** No fee, no subscription, no license key. CA/CS firms and companies can use it for client work at no cost (MIT License).

**[⬇ Download the latest version](https://github.com/cbsshekhawat18-lab/agm_automation/releases/latest)** · [How to use on Windows](#how-to-use-on-windows) · [How to use on Mac](#how-to-use-on-mac) · [Full form of every abbreviation](#glossary-full-forms-of-abbreviations) · [Cell-by-cell reference (USAGE.md)](USAGE.md)

> **About the names:** the GitHub repository is called **`agm_automation`**, which stands for *Annual General Meeting Automation*. The product is called **AGM Final Set**, and the program you double-click is **`AGM_Final_Set`** (`AGM_Final_Set.exe` on Windows). All three names refer to this same tool.

---

## What is AGM Final Set?

Under the **Companies Act, 2013** (Section 96), every Private Limited Company in India must hold an **Annual General Meeting (AGM)** with its shareholders every year. For each AGM, the company's **CA (Chartered Accountant)** or **CS (Company Secretary)** prepares a bundle of documents: the Notice calling the meeting, the Directors' Report, lists of shareholders and directors, attendance sheets, resolutions, and letters to the auditor and the **RoC (Registrar of Companies)**.

People in the profession call this bundle the **"AGM Final Set"**. It is kept in the company's records and used for the yearly filings on the **MCA (Ministry of Corporate Affairs)** portal. Examples are **AOC-4** (financial statements), **MGT-7A** (annual return of a small company) and, when an auditor is appointed, **ADT-1**.

Typing the Final Set in Word by hand usually means copying last year's file and editing names, dates and numbers in dozens of places. That takes hours per company, and mistakes slip in easily: a wrong date, an old director's name, a clause that no longer applies.

**This app removes that work:**

```
  You fill ONE Excel file          You double-click the app          You get ONE Word file
 ┌────────────────────────┐       ┌────────────────────────┐       ┌─────────────────────────┐
 │ Master_Input.xlsx      │       │                        │       │ Final_Set_<date>.docx   │
 │  • Company details     │  ──►  │     AGM_Final_Set      │  ──►  │  • Notice of AGM        │
 │  • Directors           │       │  (checks your data,    │       │  • Directors' Report    │
 │  • Shareholders        │       │   then writes every    │       │  • AOC-2, Resolutions,  │
 │  • Board meetings      │       │   document for you)    │       │    Letters, Lists ...   │
 │  • Financial figures   │       │                        │       │ + Shareholders Excel    │
 │  • Yes/No switches     │       └────────────────────────┘       └─────────────────────────┘
 └────────────────────────┘
```

- Each fact is typed **once**, such as the company name, the AGM date or a director's DIN. The app puts it in every place it belongs.
- **Yes/No switches** in the Excel decide which paragraphs appear. For example, if the auditor is being re-appointed, the auditor resolution and letters are added automatically. If not, they are left out.
- Before writing anything, the app **checks your Excel**. It tells you exactly which cell is missing or contradictory, for example a Notice sent fewer than 21 days before the AGM.

---

## Contents

1. [What is AGM Final Set?](#what-is-agm-final-set)
2. [Who needs it?](#who-needs-it)
3. [What documents does it make?](#what-documents-does-it-make)
4. [Privacy: your client data never leaves your computer](#privacy-your-client-data-never-leaves-your-computer)
5. [Before you start](#before-you-start)
6. [How to use on Windows](#how-to-use-on-windows)
7. [How to use on Mac](#how-to-use-on-mac)
8. [How to fill the Excel file](#how-to-fill-the-excel-file)
9. [After the Word file is made: finishing checklist](#after-the-word-file-is-made-finishing-checklist)
10. [Working on many clients](#working-on-many-clients)
11. [Problems and questions (FAQ)](#problems-and-questions-faq)
12. [Glossary: full forms of abbreviations](#glossary-full-forms-of-abbreviations)
13. [Run from source code (Intel Mac, Linux, developers)](#run-from-source-code-intel-mac-linux-developers)
14. [For maintainers: building and releasing](#for-maintainers-building-and-releasing)
15. [License and contact](#license-and-contact)

---

## Who needs it?

| You are… | How it helps |
|---|---|
| A **CA (Chartered Accountant)** firm doing annual compliance for client companies | Prepare each client's AGM Final Set in minutes instead of hours |
| A **CS (Company Secretary)** in practice | One consistent, standard draft for every client, every year |
| An **article assistant, accountant or compliance executive** at a CA/CS firm | No need to edit old Word files by hand; fill the Excel and generate |
| A **director or in-house accounts team** of a small Private Limited Company | Prepare your own company's AGM documents for your CA/CS to review |

**You do not need:** any programming knowledge, Python, an internet connection, an account or a login.

**What it covers:** it is built for **Indian Private Limited Companies** under the Companies Act, 2013. Public companies, listed companies, **OPCs (One Person Companies, which do not have to hold an AGM)** and **LLPs (Limited Liability Partnerships)** follow different rules and are **not** covered.

> ⚖️ **Important:** the app produces a **draft for professional review**. A qualified CA/CS must read and approve every document before it is signed or filed. The app does not give legal advice.

---

## What documents does it make?

All documents come out as **one Word file**, in this order. Some appear only when they apply:

| # | Document | What it is, simply | Included when |
|---|---|---|---|
| 1 | **Notice of AGM** | The invitation to shareholders: date, time, venue, agenda (Ordinary and Special Business), standard Notes, the **Explanatory Statement under Section 102**, and a page for the venue route map | Always |
| 2 | **Directors' Report** (Board's Report) | The Board's yearly report to shareholders under **Section 134**, in 28 numbered sections (financial summary, board meetings, auditors, deposits, **CSR**, **POSH**, employees …) | Always |
| 3 | **Form AOC-2** (Annexure A) | Disclosure of contracts with related parties under **Section 188** | Only if related-party transactions are entered |
| 4 | **List of Shareholders** | Every shareholder as on the financial year end, with totals | Always |
| 5 | **Attendance Sheet of Members** | Sheet for shareholders to sign at the AGM | Always |
| 6 | **List of Directors** | Every director, with appointment and cessation dates | Always |
| 7 | **Directors' Attendance Sheet** | Directors × board meeting dates grid | Always |
| 8 | **Certified True Copy: Director Regularisation** | The AGM resolution confirming an Additional Director as a regular director (**Section 161**) | One page per director being regularised |
| 9 | **Certified True Copy: Related Party Transaction** | The AGM resolution approving each related-party transaction | One page per transaction |
| 10 | **Certified True Copy: Auditor Re-appointment** | The AGM resolution re-appointing the Statutory Auditor (**Section 139**) | Only if the auditor is being re-appointed |
| 11 | **Intimation Letter to Auditor** | The company's letter informing the auditor of the appointment | Only if the auditor is being re-appointed |
| 12 | **Consent Letter cum Eligibility Certificate** | The auditor's consent and eligibility letter, meant to be printed on the **auditor's letterhead** | Only if the auditor is being re-appointed |
| 13 | **Details of Designated Person** | Letter to the RoC naming the company's Designated Person (**Rule 9** of the Companies (Management and Administration) Rules, 2014) | Only if this is the company's first such declaration |

**Bonus file:** each run also writes **`List_of_Shareholders_<date>.xlsx`**. It has the same 16 columns, in the same order, as the MCA *"Details of Shareholder or Debenture holder"* sheet that goes with **Form MGT-7A**, so you can paste the rows straight into it.

---

## Privacy: your client data never leaves your computer

This app was designed for the confidentiality standards of CA/CS firms.

- **100% offline.** It runs only on your computer. There is no cloud, no server and no website behind it.
- **No data is sent anywhere.** There are no network requests of any kind: no telemetry, analytics, update checks or crash reports. You can turn off Wi-Fi and it works the same.
- **No account, no login, no license server.**
- **Your files stay in your folder.** The Excel you fill and the Word file it makes stay in the folder where you put the app. Nothing is copied or synced anywhere else.
- **No real company data ships with it.** The demo file uses a made-up company, `ABC SAMPLE PRIVATE LIMITED`.
- **Open source.** Every line of code is in this repository, so anyone can check it.

📄 Full policy: [PRIVACY.md](PRIVACY.md)

---

## Before you start

**1. A supported computer**

| Computer | Use |
|---|---|
| **Windows 10 or 11** (64-bit) | The Windows download |
| **Mac with Apple Silicon** (M1, M2, M3, M4 or newer) | The Mac download |
| **Mac with an Intel processor** | The Mac download will **not** run. Use [Run from source code](#run-from-source-code-intel-mac-linux-developers) |
| **Linux** | Use [Run from source code](#run-from-source-code-intel-mac-linux-developers) |

*Not sure which Mac you have?* Click the Apple menu  → **About This Mac**. If it says **Chip: Apple M…**, you have Apple Silicon. If it says **Processor: Intel…**, you have an Intel Mac.

**2. Microsoft Excel and Microsoft Word.** Excel is for filling in the data and Word is for reviewing the result.

**3. The client's information**, usually from the audited financial statements and the company's statutory registers:

- Company: name, **CIN**, registered office, email, phone, date of incorporation, main business activity
- AGM: number (e.g. 6th), date, time, venue, Notice date and place, previous AGM date
- Directors: **DIN**, name, address, date of appointment and of cessation (if any)
- Shareholders: name, folio number, **PAN**, number of shares, nominal value
- Board meeting dates during the **FY (Financial Year)**
- Financial figures for this year and last year: revenue, expenses and taxes
- Auditor: firm name, **FRN**, address, partner name and membership number, term
- Share capital (authorised, issued, paid-up) and employee counts

---

## How to use on Windows

### Step 1: Download

1. Open the **[latest release page](https://github.com/cbsshekhawat18-lab/agm_automation/releases/latest)**.
2. Under **Assets**, click **`AGM_Final_Set-windows-<version>.zip`** (for example `AGM_Final_Set-windows-1.0.14.zip`).

### Step 2: Unzip (important)

1. Open your **Downloads** folder.
2. **Right-click** the zip file → **Extract All…** → choose a folder, for example `Documents\AGM\ClientName` → **Extract**.
3. Do **not** run the app from inside the zip without extracting it first. It will not be able to save its files.

The extracted folder contains:

```
AGM_Final_Set-1.0.14-windows\
├── AGM_Final_Set.exe          ← the app (double-click this)
├── Master_Input_DEMO.xlsx     ← sample filled with a made-up company
├── Master_Input_EMPTY.xlsx    ← blank template
├── README.md                  ← this guide
├── USAGE.md                   ← detailed cell-by-cell reference
├── PRIVACY.md
└── LICENSE
```

### Step 3: First run (creates your Excel file)

1. **Double-click `AGM_Final_Set.exe`.**
2. The first time, Windows may show a blue box: **"Windows protected your PC"**. Click **More info** → **Run anyway**.
   *(This appears because the app is not code-signed with a paid certificate. It is not a virus warning, and you only see it once.)*
3. A black window opens. The app finds no `Master_Input.xlsx` yet, so it **creates one** (a copy of the demo file) and **opens it in Excel**.
4. Press **Enter** to close the black window.

> 💡 **Want to start with a blank file instead of the demo?** Before the first run, rename `Master_Input_EMPTY.xlsx` to `Master_Input.xlsx`.
> If Windows hides file extensions, type only **`Master_Input`**. Otherwise you will end up with `Master_Input.xlsx.xlsx`.

### Step 4: Fill in the Excel

Replace the demo values with your client's data, tab by tab (see [How to fill the Excel file](#how-to-fill-the-excel-file)). Then **save** (Ctrl + S) and **close Excel**.

### Step 5: Second run (makes the Word file)

1. **Double-click `AGM_Final_Set.exe`** again.
2. The app reads your Excel and checks it.
   - If something is missing or wrong, it shows an **ERRORS** list with the tab, row and field name. Fix those cells in Excel, save, and run the app again.
   - **WARNINGS** and **INFO** notes do not stop it, but read them.
3. When it finishes, a new **`output`** folder holds your files and the Word document opens automatically:

```
AGM_Final_Set-1.0.14-windows\
├── AGM_Final_Set.exe
├── Master_Input.xlsx
└── output\
    ├── Final_Set_2026-09-05_15-04-12_IST.docx          ← your AGM Final Set
    └── List_of_Shareholders_2026-09-05_15-04-12_IST.xlsx
```

Each run makes a **new** file named with the date and time (IST). Older files are never overwritten.

### Step 6: Review and finish

Go through the [finishing checklist](#after-the-word-file-is-made-finishing-checklist).

---

## How to use on Mac

> ⚠️ The Mac download is for **Apple Silicon Macs (M1 or newer)** only. On an Intel Mac, use [Run from source code](#run-from-source-code-intel-mac-linux-developers).

### Step 1: Download

1. Open the **[latest release page](https://github.com/cbsshekhawat18-lab/agm_automation/releases/latest)**.
2. Under **Assets**, click **`AGM_Final_Set-macos-<version>.zip`** (for example `AGM_Final_Set-macos-1.0.14.zip`).

### Step 2: Unzip and move

1. Open **Downloads**. Safari usually unzips the file for you. If you still see a `.zip`, double-click it.
2. Move the folder **`AGM_Final_Set-<version>-macos`** somewhere permanent, for example `Documents/AGM/ClientName`.

The folder contains:

```
AGM_Final_Set-1.0.14-macos/
├── AGM_Final_Set              ← the app (double-click this)
├── Master_Input_DEMO.xlsx     ← sample filled with a made-up company
├── Master_Input_EMPTY.xlsx    ← blank template
├── README.md  ·  USAGE.md  ·  PRIVACY.md  ·  LICENSE
```

### Step 3: Allow the app to open (first time only)

The app is not signed with a paid Apple Developer certificate, so macOS blocks it the first time. You only need to allow it once.

**macOS 15 (Sequoia) or newer:**

1. **Double-click `AGM_Final_Set`.** macOS shows *"AGM_Final_Set" Not Opened* (or *cannot be opened because Apple cannot verify it*). Click **Done**, **not** *Move to Trash*.
2. Open **System Settings** → **Privacy & Security**.
3. Scroll down to the **Security** section. Next to *"AGM_Final_Set" was blocked…*, click **Open Anyway**.
4. Enter your Mac password (or use Touch ID), then click **Open Anyway** / **Open** again.

**macOS 13 (Ventura) or 14 (Sonoma):** **Control-click** (right-click) `AGM_Final_Set` → **Open** → **Open**.

<details>
<summary><b>Alternative: allow it with one Terminal command</b></summary>

Open **Terminal** (Applications → Utilities). Type the following with a space at the end, but **don't press Return yet**:

```bash
xattr -dr com.apple.quarantine 
```

Then **drag the `AGM_Final_Set-…-macos` folder** from Finder into the Terminal window and press **Return**. After that, double-clicking works normally.
</details>

### Step 4: First run (creates your Excel file)

1. After you allow it, a **Terminal** window opens and the app runs. The first start can take 5–15 seconds.
2. If macOS asks *"Terminal would like to access files in your Documents folder"*, click **Allow**. The app only uses its own folder.
3. The app finds no `Master_Input.xlsx` yet, so it **creates one** (a copy of the demo file) and **opens it in Excel**.
4. Press **Return** in the Terminal window, then close it.

> 💡 **Want to start with a blank file instead of the demo?** Before the first run, rename `Master_Input_EMPTY.xlsx` to `Master_Input.xlsx`.

### Step 5: Fill in the Excel

Replace the demo values with your client's data (see [How to fill the Excel file](#how-to-fill-the-excel-file)). Then **save** (⌘ Cmd + S) and **close Excel**.

### Step 6: Second run (makes the Word file)

1. **Double-click `AGM_Final_Set`** again.
2. The app checks your Excel. If you see an **ERRORS** list, fix those cells (tab, row and field are shown), save, and run it again. **WARNINGS** and **INFO** notes do not stop it.
3. When it is done, the **`output`** folder contains `Final_Set_<date-time>_IST.docx` and `List_of_Shareholders_<date-time>_IST.xlsx`, and the Word document opens automatically.

### Step 7: Review and finish

Go through the [finishing checklist](#after-the-word-file-is-made-finishing-checklist).

---

## How to fill the Excel file

Open `Master_Input.xlsx`. Start with the **START HERE** tab, which explains every tab. Then work from left to right.

> The **START HERE** tab also mentions `Generate Final Set.bat` / `.command`. Those files are only for the [source-code route](#run-from-source-code-intel-mac-linux-developers). If you downloaded the app, just double-click **AGM_Final_Set** instead.

**Colour code used in the template:**

| Cell | Meaning |
|---|---|
| **Yellow** | Type your client's value here |
| **Green** | Pick from the drop-down list; don't type |
| **Grey** | Labels. Don't edit |
| Label ending in **`*`** | Required |

Type **dates as DD/MM/YYYY**.

**The tabs:**

| Tab | Fill it? | What goes in it |
|---|---|---|
| **Company** | Always | Name, CIN, address, AGM date/time/venue, FY dates, the two signing directors, Designated Person, share capital, employee counts, RoC address |
| **Directors** | Always | One row per director. Leave *Date of Cessation* blank if the director is still on the board. Set *Regularise?* = YES for an Additional Director being regularised at this AGM |
| **Shareholders** | Always | One row per shareholder as on FY end |
| **BoardMeetings** | Always | One row per board meeting date in the FY |
| **Financials** | Always | Revenue, expenses and taxes, this year and last year. Profit is calculated for you. Reserves and Dividend: an amount or `Nil` |
| **Toggles** | Always | The **YES/NO switches** that decide which paragraphs appear. The defaults suit a typical small private company |
| **Auditor** | Always | Firm name, designation and FRN are always needed (the Directors' Report names the auditor). Partner, tenure and term are needed when re-appointing |
| **RelatedParty** | If applicable | One row per **RPT (Related Party Transaction)**. Each row adds a Notice item, an Explanatory Statement, an AOC-2 block and a resolution |
| **AuditorRemarks** | If applicable | One row per qualification or adverse remark in the audit report |
| **MaterialChanges** | If applicable | Material events between FY end and the date of the report |
| **EGMMeetings** | If applicable | One row per **EGM (Extra-Ordinary General Meeting)** held in the FY |
| **BusinessNatureChanges** | If applicable | Changes in the nature of business |
| **ShareCapitalChanges** | If applicable | Changes in share capital during the FY |

**Common situations and what to set:**

| Situation | What to do in the Excel |
|---|---|
| The auditor's term ends at this AGM and they are being re-appointed | `Toggles` → **AuditorReappointment = YES**, and fill the whole **Auditor** tab |
| An Additional Director was appointed and must be confirmed at this AGM | `Directors` → **Regularise? = YES** on that director's row |
| The company has related-party contracts needing approval | Add one row per transaction on **RelatedParty** |
| This is the company's **first AGM** | Leave **Previous AGM Date** blank on the Company tab |
| This is the company's **first financial year** | Leave **Previous FY End Date** blank and leave the previous-year column on Financials empty |
| The company has a website | `Toggles` → **CompanyHasWebsite = YES**, and fill **Website** on the Company tab |
| First time declaring the Designated Person to the RoC | `Toggles` → **FirstDesignatedPersonDeclaration = YES** |

Many switches turn on by themselves when you fill the matching tab. For example, adding a row to **EGMMeetings** turns on the EGM paragraph.

📘 For the complete reference (which cell controls which line of the Word file, all 28 switches, and every validation rule), see **[USAGE.md](USAGE.md)**.

---

## After the Word file is made: finishing checklist

1. **Read the whole document.** It is a draft; check names, dates, figures and wording.
2. **Route map:** on the *Route Map* page of the Notice, paste a map image of the AGM venue.
3. **Fill the placeholders.** When certain switches are YES, the Directors' Report leaves a placeholder in brackets for details only you know. This applies to frauds, subsidiaries, insolvency proceedings, one-time settlement and significant regulator orders. Search the document for `(Specify` and replace each one.
4. **Consent Letter:** print it on the **auditor's letterhead**, to be signed by the auditor.
5. **Signatures:** get the Notice, Directors' Report, lists, resolutions and letters signed by the directors named in the Excel.
6. **Save as PDF** in Word (*File → Save As → PDF*) for filing on the MCA portal.
7. **MGT-7A:** copy the rows from `List_of_Shareholders_<date>.xlsx` into the MCA shareholder sheet.

---

## Working on many clients

Keep **one app folder per client** (and per year), so each client has its own `Master_Input.xlsx` and `output` folder:

```
Documents/AGM/
├── Acme_Pvt_Ltd_FY2025-26/      ← copy of the app folder
│   ├── AGM_Final_Set(.exe)
│   ├── Master_Input.xlsx
│   └── output/
└── Beta_Pvt_Ltd_FY2025-26/
    ├── AGM_Final_Set(.exe)
    ├── Master_Input.xlsx
    └── output/
```

**Next year:** copy last year's client folder, update the dates and figures in `Master_Input.xlsx`, and run again.

The Excel file must be named exactly **`Master_Input.xlsx`** and must sit in the **same folder as the app**.

---

## Problems and questions (FAQ)

**The black window (Windows) opens and closes immediately.**
You probably ran the app from inside the zip. Extract it first (Step 2). If the app crashed, it writes `agm_final_set_error.log` next to itself. Attach that file to a [bug report](https://github.com/cbsshekhawat18-lab/agm_automation/issues/new?template=bug_report.yml), with **no real client data**.

**It says "Required field is empty" or lists ERRORS.**
The list shows the tab, row and field name. Fill those cells, save, and run again. A Word file is made only when there are no errors.

**My changes in Excel don't show up in the Word file.**
Make sure you **saved** the Excel, that it is named exactly `Master_Input.xlsx` (not `Master_Input (1).xlsx` or `Master_Input.xlsx.xlsx`), and that it is in the same folder as the app.

**Windows SmartScreen or my antivirus warns about the app.**
The app is not code-signed, so Windows doesn't recognise the publisher yet. Click **More info → Run anyway**. Some antivirus tools also flag unsigned packaged apps. The full source code is public, so you can check it or [build it yourself](#for-maintainers-building-and-releasing).

**Mac says "bad CPU type in executable".**
You have an Intel Mac. Use [Run from source code](#run-from-source-code-intel-mac-linux-developers).

**Mac says "permission denied".**
In Terminal, run `chmod +x ` (with a space at the end), drag the `AGM_Final_Set` file into the window, and press Return.

**The Word file didn't open by itself.**
Open the `output` folder next to the app and double-click the newest `Final_Set_….docx`.

**Does it need the internet?**
Only once, to download it. After that it works fully offline.

**Does it cost anything?**
No. It is free and open source under the MIT License, including for commercial use by firms.

**Can I change the wording of a paragraph?**
The wording is part of the app, not the Excel. The Excel holds only your data. To suggest a wording change, open a [feature request](https://github.com/cbsshekhawat18-lab/agm_automation/issues/new?template=feature_request.yml). Developers can see [CONTRIBUTING.md](CONTRIBUTING.md).

**Where do I ask a question?**
In [GitHub Discussions](https://github.com/cbsshekhawat18-lab/agm_automation/discussions). Please never post real client data there.

---

## Glossary: full forms of abbreviations

| Short form | Full form | Meaning here |
|---|---|---|
| **AGM** | Annual General Meeting | The yearly meeting of shareholders that every Private Limited Company must hold (Section 96) |
| **EGM** | Extra-Ordinary General Meeting | A shareholders' meeting held between AGMs for urgent business |
| **Final Set** | n/a | The full bundle of AGM documents: Notice, Directors' Report, lists, resolutions, letters |
| **CA** | Chartered Accountant | Member of ICAI. Audits accounts and handles compliance |
| **CS** | Company Secretary | Member of ICSI. Handles company law compliance |
| **ICAI** | Institute of Chartered Accountants of India | The body that registers CAs and audit firms |
| **ICSI** | Institute of Company Secretaries of India | The body that registers CSs |
| **MCA** | Ministry of Corporate Affairs | The government ministry. Filings are made on its online portal |
| **RoC** | Registrar of Companies | The MCA office for your state where the company is registered |
| **Pvt Ltd** | Private Limited Company | The company type this app is built for |
| **OPC** | One Person Company | Not covered; OPCs don't have to hold an AGM |
| **LLP** | Limited Liability Partnership | Not covered; LLPs don't hold AGMs |
| **CIN** | Corporate Identity Number | The company's 21-character registration number |
| **DIN** | Director Identification Number | Unique number for every director |
| **PAN** | Permanent Account Number | Income-tax ID of a shareholder |
| **FRN** | Firm Registration Number | The audit firm's ICAI registration number |
| **M. No.** | Membership Number | ICAI number of the signing audit partner |
| **KMP** | Key Managerial Personnel | Such as the CEO, CFO or Company Secretary |
| **FY** | Financial Year | 1 April to 31 March |
| **PBT / PAT** | Profit Before Tax / Profit After Tax | From the Financials tab |
| **RPT** | Related Party Transaction | A contract with a director, relative or connected company (Section 188) |
| **AOC-2** | Form AOC-2 | Disclosure of related-party contracts, attached as Annexure A to the Directors' Report |
| **AOC-4** | Form AOC-4 | MCA form for filing the financial statements, to which the Directors' Report is attached |
| **MGT-7A** | Form MGT-7A | MCA annual return form for small companies and OPCs |
| **ADT-1** | Form ADT-1 | MCA form notifying the RoC of an auditor's appointment |
| **CTC** | Certified True Copy | A copy of a resolution certified by a director as true |
| **CSR** | Corporate Social Responsibility | Section 135 spending obligation (applies only above certain limits) |
| **POSH** | Prevention of Sexual Harassment | The POSH Act, 2013; a disclosure in the Directors' Report |
| **IEPF** | Investor Education and Protection Fund | Fund for unclaimed dividends and shares |
| **IBC** | Insolvency and Bankruptcy Code, 2016 | Disclosure of any insolvency proceedings |
| **OTS** | One-Time Settlement | Settlement of a bank loan; a disclosure in the Directors' Report |
| **JV** | Joint Venture | Disclosure of subsidiaries, JVs and associates |
| **IST** | Indian Standard Time | Used in output file names |

---

## Run from source code (Intel Mac, Linux, developers)

Use this route if the ready-made app doesn't run on your computer (for example on an Intel Mac or Linux) or if you prefer running the code yourself. You don't need to be a programmer.

### 1. Install Python (one time)

- Download **Python 3.10 or newer** from **[python.org/downloads](https://www.python.org/downloads/)** and run the installer.
- **Windows:** on the first installer screen, **tick "Add python.exe to PATH"**. The `python` command built into Windows that opens the Microsoft Store will not work here.
- **Mac:** use the python.org installer; don't rely on the `python3` stub that comes with macOS.

### 2. Get the code

On the [repository page](https://github.com/cbsshekhawat18-lab/agm_automation), click the green **Code** button → **Download ZIP**, then unzip it. Or, if you use git:

```bash
git clone https://github.com/cbsshekhawat18-lab/agm_automation.git
```

### 3. Put your Excel file in place

Inside the `agm_automation` folder, create a folder named **`master`**. Copy `sample/Master_Input_EMPTY.xlsx` (or `sample/Master_Input_DEMO.xlsx`) into it and rename the copy to **`Master_Input.xlsx`**:

```
agm_automation/
├── master/
│   └── Master_Input.xlsx      ← your file goes here
├── Generate Final Set.bat     ← Windows: double-click
├── Generate Final Set.command ← Mac: double-click
└── ...
```

Fill it in and save it, as described in [How to fill the Excel file](#how-to-fill-the-excel-file).

### 4. Generate

- **Windows:** double-click **`Generate Final Set.bat`**.
- **Mac:** double-click **`Generate Final Set.command`**. The first time, allow it the same way as in [Mac Step 3](#step-3-allow-the-app-to-open-first-time-only). If you see "permission denied", run `chmod +x "Generate Final Set.command"` in Terminal from that folder.

On the first run, the launcher installs two free libraries (`python-docx` and `openpyxl`), which needs internet once. The result is written to **`output/Final_Set.docx`**.

> ⚠️ In this mode, `output/Final_Set.docx` is **replaced on every run**, and the shareholders Excel is **not** made. Rename the file if you want to keep it. If you want date-stamped files plus the shareholders Excel, exactly like the app, run `python app_main.py` (Windows) or `python3 app_main.py` (Mac/Linux) from the `agm_automation` folder.

### For developers

```bash
git clone https://github.com/cbsshekhawat18-lab/agm_automation.git
cd agm_automation
python3 -m venv .venv && source .venv/bin/activate     # Windows: .venv\Scripts\activate
pip install -r requirements.txt
mkdir -p master && cp sample/Master_Input_DEMO.xlsx master/Master_Input.xlsx
python generate_final_set.py      # → output/Final_Set.docx
python app_main.py                # → output/Final_Set_<stamp>_IST.docx + List_of_Shareholders_<stamp>_IST.xlsx
pip install pytest && pytest      # run the tests
```

**Project layout:**

```
agm_automation/
├── app_main.py                 # entry point of the packaged app (PyInstaller)
├── generate_final_set.py       # source-mode entry (used by the .bat / .command launchers)
├── Generate Final Set.bat      # Windows launcher for source mode
├── Generate Final Set.command  # Mac launcher for source mode
├── agm_final_set.spec          # PyInstaller build config
├── scripts/
│   ├── loader.py               # reads Master_Input.xlsx
│   ├── gen_final_set.py        # builds the Word file (one function per section)
│   ├── docx_helpers.py         # tables, signing blocks, letterhead
│   ├── validate_master.py      # required-field and sanity checks
│   ├── share_capital_text.py   # writes share-capital sentences from the numbers
│   └── build_master_input.py   # builds the Excel template
├── sample/
│   ├── Master_Input_DEMO.xlsx  # made-up demo company (shipped)
│   ├── Master_Input_EMPTY.xlsx # blank template (shipped)
│   └── build_demo.py           # regenerates the demo file
├── tests/                      # pytest suite
├── master/                     # YOUR real Excel files (git-ignored, never published)
├── output/                     # generated documents (git-ignored, never published)
├── build_macos.sh / build_windows.bat
└── .github/workflows/release.yml   # builds and publishes releases on tag push
```

The golden rule of this codebase: **Excel holds only data; all wording and logic live in Python.**

---

## For maintainers: building and releasing

### Build locally

```bash
pip install -r requirements.txt pyinstaller

# macOS  → dist/AGM_Final_Set-macos-<VERSION>.zip
VERSION=1.0.15 ./build_macos.sh

# Windows → dist\AGM_Final_Set-windows-<VERSION>.zip
set VERSION=1.0.15
build_windows.bat
```

### Publish a release

```bash
git tag v1.0.15
git push origin v1.0.15
```

GitHub Actions ([release.yml](.github/workflows/release.yml)) then builds the Windows app (on a Windows runner) and the Mac app (on an Apple Silicon macOS runner). It creates a GitHub Release named after the tag, with `AGM_Final_Set-windows-1.0.15.zip` and `AGM_Final_Set-macos-1.0.15.zip` attached.

The README, USAGE, PRIVACY and LICENSE files are copied into each zip, so **this README is also the guide users get inside the download**.

The apps are not code-signed, which is why users see the Windows SmartScreen and macOS Gatekeeper prompts described above. Code signing (Windows certificate, Apple Developer ID and notarization) would remove them.

---

## License and contact

**© 2026 Chandrabhan Shekhawat · Gigai Kripa Services. All rights reserved.**

Released under the **MIT License**; see [LICENSE](LICENSE). It is free for personal and commercial use, modification and redistribution, as long as the copyright and license notice are kept. It comes with no warranty.

- 🐞 Bugs and feature requests: [GitHub Issues](https://github.com/cbsshekhawat18-lab/agm_automation/issues)
- 💬 Questions: [GitHub Discussions](https://github.com/cbsshekhawat18-lab/agm_automation/discussions)
- 🔒 Security reports: [private advisory](https://github.com/cbsshekhawat18-lab/agm_automation/security/advisories/new) (see [SECURITY.md](SECURITY.md))

Maintained by [@cbsshekhawat18-lab](https://github.com/cbsshekhawat18-lab).
