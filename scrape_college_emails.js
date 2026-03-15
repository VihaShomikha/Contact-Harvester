/**
 * ============================================================
 *  COLLEGE EMAIL SCRAPER
 *  Scrapes engineering college websites and extracts official
 *  email addresses for CSE, Placement, Principal, HOD, etc.
 *
 *  Usage:
 *    node scrape_college_emails.js <path-to-excel.xlsx>
 *
 *  Example:
 *    node scrape_college_emails.js comedk_colleges_contacts.xlsx
 * ============================================================
 */

"use strict";

// ─── Imports ────────────────────────────────────────────────
const puppeteer  = require("puppeteer");
const axios      = require("axios");
const cheerio    = require("cheerio");
const ExcelJS    = require("exceljs");
const path       = require("path");
const fs         = require("fs");
const { URL }    = require("url");

// ─── CLI Argument ────────────────────────────────────────────
const DEFAULT_EXCEL = path.join(__dirname, "comedk_colleges_contacts.xlsx");
const EXCEL_FILE = process.argv[2] || DEFAULT_EXCEL;

if (!fs.existsSync(EXCEL_FILE)) {
  console.error(`\n❌  File not found: ${EXCEL_FILE}\n`);
  console.error(`Please place "comedk_colleges_contacts.xlsx" in this folder or provide a path argument:\n  node scrape_college_emails.js <path-to-excel.xlsx>`);
  process.exit(1);
}

if (!process.argv[2]) {
  console.log(`\nℹ️  No input path passed, defaulting to ${EXCEL_FILE}`);
} else {
  console.log(`\nℹ️  Using input file: ${EXCEL_FILE}`);
}

// ─── Configuration ───────────────────────────────────────────
const CONFIG = {
  // Sub-paths to attempt crawling on each college website
  TARGET_PATHS: [
    "/",
    "/contact",
    "/contact-us",
    "/contacts",
    "/contactus",
    "/cse",
    "/computer-science",
    "/computer-science-engineering",
    "/cse-department",
    "/dept/cse",
    "/departments/cse",
    "/placement",
    "/training-and-placement",
    "/tpo",
    "/placements",
    "/career",
    "/faculty",
    "/staff",
    "/administration",
    "/about",
    "/about-us",
    "/departments",
    "/principal",
    "/management",
  ],

  // Puppeteer page load timeout (ms)
  PAGE_TIMEOUT: 20000,

  // Axios request timeout (ms)
  AXIOS_TIMEOUT: 15000,

  // Delay between colleges (ms) — randomised between MIN and MAX
  DELAY_MIN: 2000,
  DELAY_MAX: 4000,

  // Delay between pages within the same college (ms)
  PAGE_DELAY: 800,

  // Max links to follow from the homepage (depth-1 links)
  MAX_DEPTH1_LINKS: 15,

  // Output sheet name
  OUTPUT_SHEET: "Scraped Contacts",

  // Realistic browser user-agent
  USER_AGENT:
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) " +
    "AppleWebKit/537.36 (KHTML, like Gecko) " +
    "Chrome/120.0.0.0 Safari/537.36",
};

// ─── Email Regex ─────────────────────────────────────────────
// Matches most valid email addresses, case-insensitive
const EMAIL_REGEX = /[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}/gi;

// ─── Email Classifier ────────────────────────────────────────
/**
 * Classifies an email address into a human-readable category
 * based on keywords found in the local part (before @).
 */
function classifyEmail(email) {
  const local = email.split("@")[0].toLowerCase();

  if (/\b(cse|cs|compsci|compscience|computersci)\b/.test(local)) {
    return "CSE Department";
  }
  if (/\b(hod|headofdept|head\.dept)\b/.test(local)) {
    return "Head of Department (HOD)";
  }
  if (/\b(placement|tpo|training|tnp|t&p|career|recruit)\b/.test(local)) {
    return "Training & Placement";
  }
  if (/\b(principal|director|chancellor|vice\.chancellor|vc|registrar)\b/.test(local)) {
    return "Administration";
  }
  if (/\b(info|admin|contact|office|support|enquiry|inquiry|help|mail|webmaster)\b/.test(local)) {
    return "General Contact";
  }
  return "Other";
}

// ─── Utilities ───────────────────────────────────────────────

/** Sleep for `ms` milliseconds. */
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

/** Random integer between min and max (inclusive). */
const randInt = (min, max) => Math.floor(Math.random() * (max - min + 1)) + min;

/**
 * Extract the base origin from a URL string.
 * Returns null if the URL is invalid.
 */
function getOrigin(urlStr) {
  try {
    return new URL(urlStr).origin;
  } catch {
    return null;
  }
}

/**
 * Normalise a college website URL: ensure it starts with http(s)://
 * and strip trailing slashes.
 */
function normaliseUrl(raw) {
  if (!raw || typeof raw !== "string") return null;
  let url = raw.trim();
  if (!url) return null;
  if (!/^https?:\/\//i.test(url)) {
    url = "https://" + url;
  }
  return url.replace(/\/+$/, "");
}

/**
 * Build a full list of URLs to crawl for a given college.
 * Combines hard-coded TARGET_PATHS with same-domain links
 * discovered on the homepage (depth-1 discovery).
 */
function buildCrawlList(baseUrl, homepageLinks) {
  const origin = getOrigin(baseUrl);
  const visited = new Set();
  const urls = [];

  // Always add hard-coded target paths first
  for (const p of CONFIG.TARGET_PATHS) {
    const full = baseUrl + p;
    if (!visited.has(full)) {
      visited.add(full);
      urls.push({ url: full, source: "target-path" });
    }
  }

  // Then add discovered links that belong to the same origin
  for (const link of homepageLinks) {
    try {
      const parsed = new URL(link, baseUrl);
      // Only same-domain and HTTP(S) links
      if (parsed.origin !== origin) continue;
      if (!["http:", "https:"].includes(parsed.protocol)) continue;
      const full = parsed.href;
      if (!visited.has(full)) {
        visited.add(full);
        urls.push({ url: full, source: "discovered" });
      }
    } catch {
      // Skip unparsable links
    }
  }

  return urls;
}

// ─── Puppeteer: Fetch page HTML + links ─────────────────────
/**
 * Uses Puppeteer to load `url` and returns:
 *   { html: string, links: string[] }
 *
 * Falls back gracefully on timeout / navigation errors.
 */
async function fetchWithPuppeteer(page, url) {
  try {
    await page.goto(url, {
      waitUntil: "domcontentloaded",
      timeout: CONFIG.PAGE_TIMEOUT,
    });

    // Wait a little for JS-rendered content
    await sleep(1200);

    const html = await page.content();

    // Extract all <a href> links
    const links = await page.evaluate(() =>
      Array.from(document.querySelectorAll("a[href]"))
        .map((a) => a.href)
        .filter(Boolean)
    );

    return { html, links };
  } catch (err) {
    // Non-fatal: return empty so we can skip this page
    return { html: "", links: [], error: err.message };
  }
}

// ─── Axios + Cheerio: Lightweight fallback fetcher ───────────
/**
 * Uses Axios + Cheerio to fetch `url` (no JS rendering).
 * Returns { html, links } or empty on error.
 */
async function fetchWithAxios(url) {
  try {
    const response = await axios.get(url, {
      timeout: CONFIG.AXIOS_TIMEOUT,
      headers: { "User-Agent": CONFIG.USER_AGENT },
      maxRedirects: 5,
      // Accept all 2xx + some 3xx; ignore SSL errors in dev
      validateStatus: (s) => s < 400,
      httpsAgent: new (require("https").Agent)({ rejectUnauthorized: false }),
    });

    const html = typeof response.data === "string" ? response.data : "";
    const $ = cheerio.load(html);
    const links = [];
    $("a[href]").each((_, el) => {
      const href = $(el).attr("href");
      if (href) links.push(href);
    });

    return { html, links };
  } catch {
    return { html: "", links: [] };
  }
}

// ─── Email Extractor ─────────────────────────────────────────
/**
 * Extracts all unique email addresses from raw HTML.
 * Strips HTML tags first, then applies the regex.
 */
function extractEmails(html) {
  if (!html) return [];

  // Remove HTML tags to avoid matching e.g. alt attributes
  const text = html.replace(/<[^>]+>/g, " ");
  const matches = text.match(EMAIL_REGEX) || [];

  // Normalise to lowercase and deduplicate
  const unique = [...new Set(matches.map((e) => e.toLowerCase()))];

  // Filter out obvious false-positives (image/font/css file extensions)
  return unique.filter((e) => {
    const domain = e.split("@")[1] || "";
    return !/\.(png|jpg|jpeg|gif|svg|woff|ttf|css|js|pdf)$/i.test(domain);
  });
}

// ─── Core: Scrape one college ────────────────────────────────
/**
 * Scrapes a single college website.
 * Returns an array of result objects:
 *   { collegeName, website, email, category, pageFound, timestamp }
 */
async function scrapeCollege(browser, collegeName, rawWebsite) {
  const results   = [];
  const timestamp = new Date().toISOString();
  const website   = normaliseUrl(rawWebsite);

  if (!website) {
    console.log(`   ⚠️  Skipping "${collegeName}" — no website URL`);
    return results;
  }

  const origin = getOrigin(website);
  if (!origin) {
    console.log(`   ⚠️  Skipping "${collegeName}" — invalid URL: ${rawWebsite}`);
    return results;
  }

  console.log(`\n🌐  Scraping: ${collegeName}`);
  console.log(`   URL: ${website}`);

  // Open a new Puppeteer page with realistic settings
  const page = await browser.newPage();
  try {
    await page.setUserAgent(CONFIG.USER_AGENT);
    await page.setExtraHTTPHeaders({ "Accept-Language": "en-US,en;q=0.9" });
    await page.setViewport({ width: 1280, height: 800 });

    // ── Step 1: Fetch the homepage to discover links ──────────
    console.log(`   📄  Loading homepage…`);
    const { html: homeHtml, links: homeLinks } = await fetchWithPuppeteer(page, website);

    // Limit discovered links to avoid crawling the whole site
    const cappedLinks = homeLinks.slice(0, CONFIG.MAX_DEPTH1_LINKS);
    const crawlList   = buildCrawlList(website, cappedLinks);

    console.log(`   🔗  Pages to crawl: ${crawlList.length}`);

    // Track all unique emails across this college to avoid duplicates
    const seenEmails = new Set();

    // Helper: record emails found on a page
    const recordEmails = (html, pageUrl) => {
      const emails = extractEmails(html);
      for (const email of emails) {
        if (seenEmails.has(email)) continue;
        seenEmails.add(email);
        results.push({
          collegeName,
          website,
          email,
          category : classifyEmail(email),
          pageFound: pageUrl,
          timestamp,
        });
      }
    };

    // Record emails from the homepage HTML we already fetched
    recordEmails(homeHtml, website);

    // ── Step 2: Crawl each target page ───────────────────────
    for (const { url: targetUrl, source } of crawlList) {
      // Don't re-visit the homepage itself
      if (targetUrl === website || targetUrl === website + "/") continue;

      await sleep(CONFIG.PAGE_DELAY);

      // Try Puppeteer first; fall back to Axios for speed on later pages
      let html = "";
      if (source === "target-path") {
        // For well-known paths, Axios is faster and sufficient
        const axiosResult = await fetchWithAxios(targetUrl);
        html = axiosResult.html;

        // If Axios returned nothing useful, try Puppeteer
        if (!html || html.length < 500) {
          const puppResult = await fetchWithPuppeteer(page, targetUrl);
          html = puppResult.html;
        }
      } else {
        // Discovered links — quick Axios fetch
        const axiosResult = await fetchWithAxios(targetUrl);
        html = axiosResult.html;
      }

      if (html) {
        const before = results.length;
        recordEmails(html, targetUrl);
        const found = results.length - before;
        if (found > 0) {
          console.log(`   ✅  ${targetUrl} → ${found} new email(s)`);
        }
      }
    }

    // Summary for this college
    if (results.length === 0) {
      console.log(`   ℹ️  No emails found for ${collegeName}`);
    } else {
      console.log(`   📧  Total emails found: ${results.length}`);
    }
  } finally {
    await page.close();
  }

  return results;
}

// ─── Excel: Read Colleges ────────────────────────────────────
/**
 * Reads the input Excel file and returns an array of
 * { collegeName, website } objects.
 * Ignores rows with missing College Name or Website.
 */
async function readColleges(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const sheet = workbook.worksheets[0]; // First sheet
  const colleges = [];

  // Build a header → column-index map from the first row
  const headerRow = sheet.getRow(1);
  const headerMap = {};
  headerRow.eachCell((cell, colNum) => {
    const val = (cell.value || "").toString().trim().toLowerCase();
    headerMap[val] = colNum;
  });

  console.log("\n📊  Detected headers:", Object.keys(headerMap).join(", "));

  // Resolve column indices for the two columns we care about
  // Support a few header name variants
  const nameCol = headerMap["college name"] || headerMap["collegename"] || null;
  const webCol  =
    headerMap["college website"] ||
    headerMap["website"] ||
    headerMap["collegwebsite"] ||
    headerMap["web site"] ||
    null;

  if (!nameCol || !webCol) {
    throw new Error(
      `Could not find required columns.\n` +
        `Looking for "College Name" and "College Website".\n` +
        `Found headers: ${Object.keys(headerMap).join(", ")}`
    );
  }

  sheet.eachRow((row, rowNum) => {
    if (rowNum === 1) return; // Skip header row
    const name    = (row.getCell(nameCol).value || "").toString().trim();
    const website = (row.getCell(webCol).value  || "").toString().trim();
    if (name && website) {
      colleges.push({ collegeName: name, website });
    }
  });

  console.log(`\n✅  Loaded ${colleges.length} colleges from Excel\n`);
  return { workbook, colleges };
}

// ─── Excel: Write Results ────────────────────────────────────
/**
 * Appends a new sheet "Scraped Contacts" to the workbook
 * (removes any existing sheet with the same name first)
 * and writes all scraped results.
 */
async function writeResults(workbook, filePath, allResults) {
  // Remove existing output sheet if present
  const existing = workbook.getWorksheet(CONFIG.OUTPUT_SHEET);
  if (existing) {
    workbook.removeWorksheet(existing.id);
  }

  const sheet = workbook.addWorksheet(CONFIG.OUTPUT_SHEET);

  // ── Header Row ────────────────────────────────────────────
  sheet.columns = [
    { header: "College Name", key: "collegeName", width: 40 },
    { header: "Website",      key: "website",     width: 35 },
    { header: "Email",        key: "email",       width: 35 },
    { header: "Category",     key: "category",    width: 25 },
    { header: "Page Found",   key: "pageFound",   width: 50 },
    { header: "Timestamp",    key: "timestamp",   width: 22 },
  ];

  // Style the header row
  const headerRow = sheet.getRow(1);
  headerRow.eachCell((cell) => {
    cell.font      = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill      = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
    cell.alignment = { vertical: "middle", horizontal: "center" };
    cell.border    = {
      top:    { style: "thin" },
      left:   { style: "thin" },
      bottom: { style: "thin" },
      right:  { style: "thin" },
    };
  });
  headerRow.height = 22;

  // ── Category Colour Map ──────────────────────────────────
  const CATEGORY_COLORS = {
    "CSE Department"           : "FFD6E4BC", // light green
    "Head of Department (HOD)" : "FFFCE4D6", // light orange
    "Training & Placement"     : "FFD9E1F2", // light blue
    "Administration"           : "FFFFF2CC", // light yellow
    "General Contact"          : "FFF2F2F2", // light grey
    "Other"                    : "FFFFFFFF", // white
  };

  // ── Data Rows ────────────────────────────────────────────
  for (const row of allResults) {
    const dataRow  = sheet.addRow(row);
    const bgColour = CATEGORY_COLORS[row.category] || "FFFFFFFF";
    dataRow.eachCell((cell) => {
      cell.fill = {
        type    : "pattern",
        pattern : "solid",
        fgColor : { argb: bgColour },
      };
      cell.border = {
        top:    { style: "hair" },
        left:   { style: "hair" },
        bottom: { style: "hair" },
        right:  { style: "hair" },
      };
      cell.alignment = { vertical: "middle" };
    });
  }

  // Auto-filter on header row
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to:   { row: 1, column: 6 },
  };

  // Freeze the header row
  sheet.views = [{ state: "frozen", xSplit: 0, ySplit: 1 }];

  // Save the workbook back to the same file
  await workbook.xlsx.writeFile(filePath);
  console.log(`\n💾  Results written to: ${path.resolve(filePath)}`);
  console.log(`    Sheet: "${CONFIG.OUTPUT_SHEET}"  |  Rows: ${allResults.length}`);
}

// ─── Main ────────────────────────────────────────────────────
async function main() {
  console.log("═══════════════════════════════════════════════");
  console.log("       COLLEGE EMAIL SCRAPER  v1.0             ");
  console.log("═══════════════════════════════════════════════\n");

  // ── Read Excel ───────────────────────────────────────────
  const { workbook, colleges } = await readColleges(EXCEL_FILE);

  // ── Launch Puppeteer ─────────────────────────────────────
  console.log("🚀  Launching Puppeteer browser…");
  const browser = await puppeteer.launch({
    headless: "new",           // Headless Chrome
    args: [
      "--no-sandbox",
      "--disable-setuid-sandbox",
      "--disable-dev-shm-usage",
      "--disable-blink-features=AutomationControlled",  // hide automation flags
      "--disable-extensions",
      "--ignore-certificate-errors",                    // handle SSL issues
    ],
    ignoreHTTPSErrors: true,
  });

  // ── Scrape Each College ───────────────────────────────────
  const allResults = [];
  const total      = colleges.length;

  for (let i = 0; i < total; i++) {
    const { collegeName, website } = colleges[i];
    console.log(`\n[${i + 1}/${total}]`);

    try {
      const results = await scrapeCollege(browser, collegeName, website);
      allResults.push(...results);
    } catch (err) {
      console.error(`   ❌  Error scraping "${collegeName}": ${err.message}`);
    }

    // Polite delay between colleges (skip after the last one)
    if (i < total - 1) {
      const delay = randInt(CONFIG.DELAY_MIN, CONFIG.DELAY_MAX);
      console.log(`   ⏳  Waiting ${delay}ms before next college…`);
      await sleep(delay);
    }
  }

  // ── Close Browser ────────────────────────────────────────
  await browser.close();
  console.log("\n✅  Browser closed.");

  // ── Write Results to Excel ───────────────────────────────
  if (allResults.length === 0) {
    console.log("\n⚠️   No emails were found across all colleges.");
  } else {
    await writeResults(workbook, EXCEL_FILE, allResults);
  }

  // ── Summary ──────────────────────────────────────────────
  console.log("\n═══════════════════════════════════════════════");
  console.log("                   SUMMARY                     ");
  console.log("═══════════════════════════════════════════════");
  console.log(`  Colleges processed : ${total}`);
  console.log(`  Total emails found : ${allResults.length}`);

  // Breakdown by category
  const breakdown = {};
  for (const r of allResults) {
    breakdown[r.category] = (breakdown[r.category] || 0) + 1;
  }
  for (const [cat, count] of Object.entries(breakdown)) {
    console.log(`    ${cat.padEnd(30)} : ${count}`);
  }

  console.log("\n✅  Done!\n");
}

// ─── Entry Point ─────────────────────────────────────────────
main().catch((err) => {
  console.error("\n❌  Fatal error:", err.message);
  process.exit(1);
});
