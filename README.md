```
 ██████╗ ██████╗ ███╗   ██╗████████╗ █████╗  ██████╗████████╗
██╔════╝██╔═══██╗████╗  ██║╚══██╔══╝██╔══██╗██╔════╝╚══██╔══╝
██║     ██║   ██║██╔██╗ ██║   ██║   ███████║██║        ██║   
██║     ██║   ██║██║╚██╗██║   ██║   ██╔══██║██║        ██║   
╚██████╗╚██████╔╝██║ ╚████║   ██║   ██║  ██║╚██████╗   ██║   
 ╚═════╝ ╚═════╝ ╚═╝  ╚═══╝   ╚═╝   ╚═╝  ╚═╝ ╚═════╝   ╚═╝  

 ██╗  ██╗ █████╗ ██████╗ ██╗   ██╗███████╗███████╗████████╗███████╗██████╗
 ██║  ██║██╔══██╗██╔══██╗██║   ██║██╔════╝██╔════╝╚══██╔══╝██╔════╝██╔══██╗
 ███████║███████║██████╔╝██║   ██║█████╗  ███████╗   ██║   █████╗  ██████╔╝
 ██╔══██║██╔══██║██╔══██╗╚██╗ ██╔╝██╔══╝  ╚════██║   ██║   ██╔══╝  ██╔══██╗
 ██║  ██║██║  ██║██║  ██║ ╚████╔╝ ███████╗███████║   ██║   ███████╗██║  ██║
 ╚═╝  ╚═╝╚═╝  ╚═╝╚═╝  ╚═╝  ╚═══╝  ╚══════╝╚══════╝   ╚═╝   ╚══════╝╚═╝  ╚═╝
```

<div align="center">

**Automated contact intelligence for engineering institutions**

[![Node.js](https://img.shields.io/badge/Node.js-18+-339933?style=flat-square&logo=nodedotjs&logoColor=white)](https://nodejs.org)
[![Puppeteer](https://img.shields.io/badge/Puppeteer-Headless_Chrome-40B5A4?style=flat-square&logo=googlechrome&logoColor=white)](https://pptr.dev)
[![ExcelJS](https://img.shields.io/badge/ExcelJS-Output-217346?style=flat-square&logo=microsoftexcel&logoColor=white)](https://github.com/exceljs/exceljs)
[![License](https://img.shields.io/badge/License-MIT-blue?style=flat-square)](LICENSE)

</div>

---

## What It Does

**Contact Harvester** crawls engineering college websites, intelligently discovers contact pages, and extracts official email addresses — then classifies and exports everything into a colour-coded Excel sheet.

Built to handle **300+ institutions** in one run.

```
Input Excel  ──►  Puppeteer + Axios  ──►  Email Extraction  ──►  Classified Output
(300+ rows)        (dual fetcher)         (regex + dedup)         (new Excel sheet)
```

---

## Features

| | |
|---|---|
| **Dual fetcher** | Puppeteer for JS-heavy pages · Axios+Cheerio for static pages |
| **Smart crawling** | 20+ target paths per domain + homepage link discovery |
| **Auto-classification** | CSE · Placement · HOD · Administration · General |
| **Anti-blocking** | Randomised delays · Realistic user-agent · SSL bypass |
| **Clean output** | Colour-coded Excel sheet with filters, frozen headers, timestamps |
| **Fault-tolerant** | Skips broken sites · Handles timeouts · Logs everything |

---

## How Emails Are Classified

```
Email local-part keyword          →  Category
─────────────────────────────────────────────────────────
cse / cs / compsci                →  CSE Department
hod / headofdept                  →  Head of Department
placement / tpo / tnp / recruit   →  Training & Placement
principal / director / registrar  →  Administration
info / admin / contact / office   →  General Contact
everything else                   →  Other
```

---

## Pages Crawled Per Domain

The crawler targets these paths automatically, plus up to **15 same-domain links** discovered on the homepage:

```
/contact          /contact-us       /contacts
/cse              /computer-science /computer-science-engineering
/placement        /training-and-placement        /tpo
/faculty          /staff            /administration
/about            /departments      /principal      /management
```

---

## Installation

**Prerequisites:** Node.js ≥ 18, npm ≥ 9

```bash
# Clone the repo
git clone https://github.com/your-username/contact-harvester.git
cd contact-harvester

# Install dependencies
# (Puppeteer will download Chromium ~170MB on first install)
npm install
```

---

## Usage

```bash
node scrape_college_emails.js <path-to-excel.xlsx>
```

**Example**

```bash
node scrape_college_emails.js comedk_colleges_contacts.xlsx
```

The script reads the **first sheet** of your Excel file. It expects these two columns (all other columns are ignored):

```
College Name      College Website
──────────────    ───────────────────────
RVCE              https://www.rvce.edu.in
BMS College       https://www.bmsce.ac.in
...
```

When complete, a new sheet named **`Scraped Contacts`** is added to the **same file** with these columns:

```
College Name  │  Website  │  Email  │  Category  │  Page Found  │  Timestamp
```

---

## Output Preview

```
╔══════════════════════════╦═══════════════════════╦════════════════════════════╦══════════════════════╗
║ College Name             ║ Email                 ║ Category                   ║ Page Found           ║
╠══════════════════════════╬═══════════════════════╬════════════════════════════╬══════════════════════╣
║ RV College of Engg       ║ cse@rvce.edu.in       ║ CSE Department             ║ /cse                 ║
║ BMS College of Engg      ║ placement@bmsce.ac.in ║ Training & Placement       ║ /placement           ║
║ PESIT                    ║ principal@pes.edu      ║ Administration             ║ /contact             ║
║ Dayananda Sagar          ║ info@dsce.edu.in       ║ General Contact            ║ /                   ║
╚══════════════════════════╩═══════════════════════╩════════════════════════════╩══════════════════════╝
```

---

## Performance

| Colleges | Estimated Runtime | Recommended Approach |
|---|---|---|
| 1 – 50 | ~2–4 hrs | Single run |
| 50 – 150 | ~6–10 hrs | 3 parallel batches |
| 150 – 300+ | ~10–20 hrs | 6 parallel batches |

**Running in parallel batches** — split your Excel into chunks and run each in a separate terminal:

```bash
# Terminal 1
node scrape_college_emails.js batch_01.xlsx

# Terminal 2
node scrape_college_emails.js batch_02.xlsx

# Terminal 3
node scrape_college_emails.js batch_03.xlsx
```

---

## Configuration

All tuneable settings live at the top of the script:

```js
const CONFIG = {
  PAGE_TIMEOUT    : 20000,   // ms — Puppeteer page load timeout
  AXIOS_TIMEOUT   : 15000,   // ms — Axios request timeout
  DELAY_MIN       : 2000,    // ms — min delay between colleges
  DELAY_MAX       : 4000,    // ms — max delay between colleges
  PAGE_DELAY      : 800,     // ms — delay between pages within a college
  MAX_DEPTH1_LINKS: 15,      // max homepage links to follow
};
```

---

## Tech Stack

[![Node.js](https://img.shields.io/badge/Node.js-339933?style=flat-square&logo=nodedotjs&logoColor=white)](https://nodejs.org)
[![Puppeteer](https://img.shields.io/badge/Puppeteer-40B5A4?style=flat-square&logo=googlechrome&logoColor=white)](https://pptr.dev)
[![Axios](https://img.shields.io/badge/Axios-5A29E4?style=flat-square&logo=axios&logoColor=white)](https://axios-http.com)
[![Cheerio](https://img.shields.io/badge/Cheerio-E88C1F?style=flat-square)](https://cheerio.js.org)
[![ExcelJS](https://img.shields.io/badge/ExcelJS-217346?style=flat-square&logo=microsoftexcel&logoColor=white)](https://github.com/exceljs/exceljs)

---

## Project Structure

```
contact-harvester/
├── scrape_college_emails.js   ─  main script
├── package.json               ─  dependencies
└── README.md
```

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `Cannot find module 'puppeteer'` | Run `npm install` |
| Site times out consistently | Increase `PAGE_TIMEOUT` in CONFIG |
| No emails found | College may not publish emails publicly |
| Excel columns not detected | Ensure headers are exactly `College Name` and `College Website` |
| Script crashes mid-run | Check Node.js version is ≥ 18 |

---

## License

MIT — free to use, modify, and distribute.
