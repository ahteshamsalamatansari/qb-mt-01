import React, { useState, useEffect, useRef, useMemo } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";
import {
  BarChart, Bar, PieChart, Pie, Cell, RadarChart, Radar,
  PolarGrid, PolarAngleAxis, PolarRadiusAxis,
  XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Legend
} from "recharts";
import {
  Upload, FileSpreadsheet, AlertTriangle, CheckCircle, XCircle,
  Loader2, BarChart3, ListChecks, Sparkles, Globe, History,
  Settings, Download, ArrowRight, ArrowLeft, Database, Shield, Zap,
  Eye, FileText, TrendingUp, AlertCircle, Plus, Trash2, X,
  ChevronRight, ChevronDown, Search, Filter, Activity,
  Layers, BookOpen, Award, Target, Cpu, Beaker, Hash,
  RefreshCw, Save, Play, FileCheck, Info, ExternalLink,
  Link2, ColumnsIcon, Briefcase
} from "lucide-react";

// ─────────────────────────────────────────────────────────────────────────────
// THEME — "Audit Atelier": editorial, refined, ink-on-paper enterprise tool
// ─────────────────────────────────────────────────────────────────────────────
const theme = {
  paper: "#F5F1EA",
  paperDark: "#EFE9DD",
  ink: "#1A1F2E",
  inkSoft: "#2D3344",
  inkMuted: "#5A6075",
  rule: "#D8D0BE",
  ruleSoft: "#E8E0CE",
  oxblood: "#9C2A2A",       // MAJOR errors
  oxbloodSoft: "#F5DCDC",
  ochre: "#C68B17",         // MINOR errors
  ochreSoft: "#F7E8C7",
  forest: "#2D5F3F",
  forestSoft: "#D8E8DD",
  teal: "#0E5E5C",
  tealSoft: "#CDE0DF",
  parchment: "#FBF7EE",
  plum: "#6E3F73",          // contextual (AI)
  plumSoft: "#E8D8EC",
};

const fonts = {
  display: '"Fraunces", "Playfair Display", Georgia, serif',
  body: '"Plus Jakarta Sans", "Geist", -apple-system, BlinkMacSystemFont, sans-serif',
  mono: '"JetBrains Mono", "IBM Plex Mono", ui-monospace, monospace',
};

const FontInjector = () => {
  useEffect(() => {
    const id = "audit-atelier-fonts";
    if (document.getElementById(id)) return;
    const link = document.createElement("link");
    link.id = id;
    link.rel = "stylesheet";
    link.href =
      "https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,300;9..144,400;9..144,500;9..144,600;9..144,700&family=Plus+Jakarta+Sans:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;500;600&display=swap";
    document.head.appendChild(link);
  }, []);
  return null;
};

// ═════════════════════════════════════════════════════════════════════════════
// QC ERROR TYPES TAXONOMY
// Aligned with the official QC Error Types document.
// Severity is the *default* — actual classification is dynamic based on
// project mandatory-field configuration.
// ═════════════════════════════════════════════════════════════════════════════

const QC = {
  // ── MAJOR (high-impact) ──
  WRONG_EMAIL:           { code: "WRONG_EMAIL",           name: "Wrong Email",                   severity: "major", group: "Email",   fix: "Verify the contact and re-source the correct email" },
  INVALID_EMAIL:         { code: "INVALID_EMAIL",         name: "Invalid Email",                 severity: "major", group: "Email",   fix: "Re-verify via email validator; replace if undeliverable" },
  DUPLICATE_LEAD:        { code: "DUPLICATE_LEAD",        name: "Duplicate Leads",               severity: "major", group: "Integrity", fix: "Merge or remove the duplicate record" },
  EMAIL_NOT_FOUND:       { code: "EMAIL_NOT_FOUND",       name: "Email Not Found",               severity: "major", group: "Email",   fix: "Source the email — required by client spec" },
  LEAD_NOT_FOUND:        { code: "LEAD_NOT_FOUND",        name: "Lead Not Found",                severity: "major", group: "Contact", fix: "Required contact missing — re-source from LinkedIn/web" },
  WRONG_CONTACT:         { code: "WRONG_CONTACT",         name: "Wrong Person / Contact",        severity: "major", group: "Contact", fix: "Replace with correct decision-maker per project brief" },
  COMPANY_NOT_RELEVANT:  { code: "COMPANY_NOT_RELEVANT",  name: "Company Not Relevant",          severity: "major", group: "Company", fix: "Remove — does not match ICP" },
  WRONG_INDUSTRY:        { code: "WRONG_INDUSTRY",        name: "Wrong Industry",                severity: "major", group: "Company", fix: "Re-classify industry per company profile" },
  WRONG_EMPLOYEE_SIZE:   { code: "WRONG_EMPLOYEE_SIZE",   name: "Wrong Employee Size",           severity: "major", group: "Company", fix: "Verify size band against LinkedIn/source" },
  WRONG_COMPANY_NAME:    { code: "WRONG_COMPANY_NAME",    name: "Wrong Company Name",            severity: "major", group: "Company", fix: "Correct legal/trading name" },
  WRONG_COMPANY_WEBSITE: { code: "WRONG_COMPANY_WEBSITE", name: "Wrong Company Website",         severity: "major", group: "Company", fix: "Verify and replace with the correct domain" },
  WEBSITE_NOT_WORKING:   { code: "WEBSITE_NOT_WORKING",   name: "Website Not Working",           severity: "major", group: "Company", fix: "Replace with a working URL or flag company status" },
  WRONG_LINKEDIN:        { code: "WRONG_LINKEDIN",        name: "Wrong LinkedIn Profile",        severity: "major", group: "Contact", fix: "Replace with the correct profile URL" },
  LINKEDIN_NOT_ACCESS:   { code: "LINKEDIN_NOT_ACCESS",   name: "LinkedIn URL Not Accessible",   severity: "major", group: "Contact", fix: "Profile may be deleted or private — re-source" },
  WRONG_LOCATION:        { code: "WRONG_LOCATION",        name: "Wrong Location",                severity: "major", group: "Location",fix: "Verify country/city against company HQ" },
  WRONG_ADDRESS:         { code: "WRONG_ADDRESS",         name: "Wrong Address",                 severity: "major", group: "Location",fix: "Cross-check address with primary source" },
  WRONG_PHONE:           { code: "WRONG_PHONE",           name: "Wrong Phone Number",            severity: "major", group: "Contact", fix: "Re-source phone — failed format / country code check" },
  DOMAIN_MISMATCH:       { code: "DOMAIN_MISMATCH",       name: "Wrong Company Email/Domain",    severity: "major", group: "Email",   fix: "Email domain doesn't match company website domain" },
  COMMENT_MISSING:       { code: "COMMENT_MISSING",       name: "Company Comment Missing",       severity: "major", group: "Content", fix: "Required comment field is empty" },
  INCORRECT_DETAILS:     { code: "INCORRECT_DETAILS",     name: "Incorrect Details",             severity: "major", group: "Integrity",fix: "Field appears to contain wrong information" },
  COPY_PASTE:            { code: "COPY_PASTE",            name: "Copy-Paste Mistake",            severity: "major", group: "Integrity",fix: "Value appears in the wrong column — column shift suspected" },

  // ── MINOR (low-impact) ──
  SPELLING:              { code: "SPELLING",              name: "Spelling Mistake",              severity: "minor", group: "Format", fix: "Review spelling" },
  CAPITALIZATION:        { code: "CAPITALIZATION",        name: "Capitalization Issue",          severity: "minor", group: "Format", fix: "Normalize capitalization (e.g., title case)" },
  LINKEDIN_FORMAT:       { code: "LINKEDIN_FORMAT",       name: "LinkedIn URL Formatting Issue", severity: "minor", group: "Format", fix: "Standardize to https://linkedin.com/in/<slug>" },
  ADDRESS_INCOMPLETE:    { code: "ADDRESS_INCOMPLETE",    name: "Address Incomplete",            severity: "minor", group: "Format", fix: "Complete missing address parts" },
  EXTRA_SPACE:           { code: "EXTRA_SPACE",           name: "Extra Space",                   severity: "minor", group: "Format", fix: "Trim leading/trailing or collapse multiple spaces" },
  FORMAT_ISSUE:          { code: "FORMAT_ISSUE",          name: "Small Formatting Issue",        severity: "minor", group: "Format", fix: "Tidy formatting" },
  LINKEDIN_MISSING:      { code: "LINKEDIN_MISSING",      name: "Missing LinkedIn URL",          severity: "minor", group: "Format", fix: "Add LinkedIn URL if available" },
  SOURCE_URL_MISSING:    { code: "SOURCE_URL_MISSING",    name: "Missing Source URL",            severity: "minor", group: "Format", fix: "Add the source/proof URL" },
  ALIGNMENT_ISSUE:       { code: "ALIGNMENT_ISSUE",       name: "Small Data Alignment Issue",    severity: "minor", group: "Format", fix: "Align column data" },

  // ── COLUMN-LEVEL (special, not row-level) ──
  COLUMN_FULLY_EMPTY:    { code: "COLUMN_FULLY_EMPTY",    name: "Column Fully Empty",            severity: "major", group: "Column", fix: "Either remove the column or populate the data" },
};

const QC_LIST = Object.values(QC);
const QC_GROUPS = ["Email", "Contact", "Company", "Location", "Integrity", "Content", "Format", "Column"];

// ═════════════════════════════════════════════════════════════════════════════
// HELPERS
// ═════════════════════════════════════════════════════════════════════════════

const isEmpty = (v) => v === null || v === undefined || String(v).trim() === "";

const cleanStr = (v) => String(v ?? "").trim();

const hasExtraSpace = (v) => {
  if (typeof v !== "string") return false;
  return v !== v.trim() || /\s{2,}/.test(v);
};

const hasAllCapsOrAllLower = (v) => {
  if (typeof v !== "string") return false;
  const trimmed = v.trim();
  if (trimmed.length < 4) return false;
  // All caps containing letters (not acronyms only)
  if (/[A-Z]/.test(trimmed) && trimmed === trimmed.toUpperCase() && /\s/.test(trimmed)) return true;
  // All lower with spaces
  if (/[a-z]/.test(trimmed) && trimmed === trimmed.toLowerCase() && /\s/.test(trimmed)) return true;
  return false;
};

const extractDomain = (urlOrEmail) => {
  if (!urlOrEmail) return "";
  let s = String(urlOrEmail).trim().toLowerCase();
  if (s.includes("@")) s = s.split("@")[1] || "";
  s = s.replace(/^https?:\/\//, "").replace(/^www\./, "").split("/")[0].split("?")[0];
  return s;
};

// strip generic suffixes for "core domain" comparison: acme.com vs acme.co.uk
const coreDomain = (d) => {
  if (!d) return "";
  const parts = d.split(".");
  if (parts.length <= 1) return d;
  // remove final TLD-like part(s)
  return parts.slice(0, -1).join(".").replace(/^www\./, "");
};

const FREE_EMAIL_DOMAINS = new Set([
  "gmail.com","yahoo.com","yahoo.co.in","yahoo.co.uk","outlook.com","hotmail.com",
  "live.com","aol.com","icloud.com","me.com","mac.com","protonmail.com","pm.me",
  "msn.com","ymail.com","rediffmail.com","zoho.com","mail.com","gmx.com","yandex.com",
  "proton.me","fastmail.com","tutanota.com",
]);

const isFreeEmailDomain = (domain) => FREE_EMAIL_DOMAINS.has(domain);

const tokenize = (s) => String(s || "").toLowerCase().replace(/[^a-z0-9 ]+/g, " ").split(/\s+/).filter(Boolean);

const namesOverlap = (nameA, nameB) => {
  const a = new Set(tokenize(nameA));
  const b = new Set(tokenize(nameB));
  if (a.size === 0 || b.size === 0) return false;
  for (const t of a) if (t.length >= 3 && b.has(t)) return true;
  return false;
};

// ═════════════════════════════════════════════════════════════════════════════
// REGEX
// ═════════════════════════════════════════════════════════════════════════════

const RX = {
  email:    /^[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}$/i,
  url:      /^https?:\/\/[^\s/$.?#].[^\s]*$/i,
  urlLoose: /^([a-z0-9\-]+\.)+[a-z]{2,}(\/.*)?$/i,
  phone:    /^[+]?[\d][\d\s\-().]{6,20}$/,
  linkedinPerson:  /^https?:\/\/(?:[a-z]+\.)?linkedin\.com\/in\/[A-Za-z0-9\-_%]+\/?(?:\?.*)?$/i,
  linkedinCompany: /^https?:\/\/(?:[a-z]+\.)?linkedin\.com\/company\/[A-Za-z0-9\-_%]+\/?(?:\?.*)?$/i,
  linkedinAny:     /linkedin\.com\/(in|company|pub)\//i,
  testEmailLocal:  /^(test|fake|dummy|sample|example|noreply|no-reply|info|admin|abc|xyz|aaa|bbb)[\d_\-]*$/i,
  placeholder:     /^(n\/?a|none|null|tbd|to be confirmed|unknown|--+|\.|\.\.|x+|test+)$/i,
};

// ═════════════════════════════════════════════════════════════════════════════
// EXCEL PARSING (HYPERLINK-AWARE)
// SheetJS exposes hyperlinks via cell.l.Target. We must capture this so that
// "Source" cells that display a label but contain a real link are NOT flagged
// as "Wrong Company Website" or "Missing Source URL".
// ═════════════════════════════════════════════════════════════════════════════

// Build a hyperlink map for a sheet: { "<row>__<col>": "https://..." }
const extractHyperlinks = (ws) => {
  const map = {};
  if (!ws || !ws["!ref"]) return map;
  const range = XLSX.utils.decode_range(ws["!ref"]);
  for (let R = range.s.r; R <= range.e.r; R++) {
    for (let C = range.s.c; C <= range.e.c; C++) {
      const addr = XLSX.utils.encode_cell({ r: R, c: C });
      const cell = ws[addr];
      if (cell && cell.l && cell.l.Target) {
        // R is 0-indexed, so display row = R+1
        map[`${R}__${C}`] = String(cell.l.Target);
      }
    }
  }
  return map;
};

const detectSheetRoles = (workbook) => {
  const introKeywords = /intro|instruction|overview|guide|sop|rule|brief|read.?me|definition|spec|requirement/i;
  const sheets = workbook.SheetNames.map((name) => {
    const ws = workbook.Sheets[name];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    const links = extractHyperlinks(ws);
    const nonEmptyRows = data.filter((r) => r.some((c) => !isEmpty(c)));
    const maxCols = Math.max(0, ...nonEmptyRows.map((r) => r.length));
    const score =
      (introKeywords.test(name) ? 100 : 0) +
      (nonEmptyRows.length < 60 ? 18 : 0) +
      (maxCols <= 3 ? 14 : 0);
    return {
      name,
      rowCount: nonEmptyRows.length,
      colCount: maxCols,
      introScore: score,
      isIntro: score >= 100 || (score >= 30 && nonEmptyRows.length < 30 && maxCols <= 2),
      raw: data,
      hyperlinks: links,
    };
  });
  const hasData = sheets.some((s) => !s.isIntro);
  if (!hasData && sheets.length > 1) {
    const largest = sheets.reduce((a, b) => (b.rowCount > a.rowCount ? b : a));
    largest.isIntro = false;
  }
  return sheets;
};

const parseIntroMetadata = (introSheet) => {
  if (!introSheet) return { fields: [], rawText: "", mandatoryFields: [] };
  const fields = [];
  const lines = [];
  for (const row of introSheet.raw) {
    const cells = row.map((c) => String(c || "").trim()).filter(Boolean);
    if (cells.length === 0) continue;
    lines.push(cells.join(" | "));
    if (cells.length >= 2) fields.push({ key: cells[0], value: cells.slice(1).join(" | ") });
    else if (cells.length === 1) fields.push({ key: "Note", value: cells[0] });
  }
  const rawText = lines.join("\n");
  return { fields, rawText, mandatoryFields: detectMandatoryFromText(rawText, fields) };
};

// Heuristic detection of mandatory fields from intro text
const detectMandatoryFromText = (rawText, fields) => {
  const found = new Set();
  const text = rawText.toLowerCase();
  // Common mandatory phrases
  const KNOWN = ["email", "phone", "first name", "last name", "full name", "company", "company name",
                 "website", "linkedin", "industry", "title", "job title", "designation", "country",
                 "city", "address", "employee size", "revenue", "source url", "comment"];
  for (const f of fields) {
    const v = (f.value || "").toLowerCase();
    const k = (f.key || "").toLowerCase();
    if (/(mandator|required|must|compulsor)/.test(v) || /(mandator|required|must|compulsor)/.test(k)) {
      // Try to extract field name from value
      for (const target of KNOWN) {
        if (v.includes(target) || k.includes(target)) found.add(target);
      }
    }
  }
  // Also scan global lines
  const globalMandatory = /mandator[yi]\s*(field|column)?s?\s*[:\-]/i;
  if (globalMandatory.test(rawText)) {
    const idx = rawText.toLowerCase().search(globalMandatory);
    const tail = rawText.slice(idx, idx + 400).toLowerCase();
    for (const target of KNOWN) if (tail.includes(target)) found.add(target);
  }
  return [...found];
};

const parseDataSheet = (sheet) => {
  if (!sheet || sheet.raw.length === 0) return { headers: [], rows: [], hyperlinks: {} };
  let headerIdx = 0;
  for (let i = 0; i < Math.min(5, sheet.raw.length); i++) {
    const r = sheet.raw[i];
    const filled = r.filter((c) => !isEmpty(c)).length;
    if (filled >= 2 && filled >= r.length * 0.5) { headerIdx = i; break; }
  }
  const headers = sheet.raw[headerIdx].map((h, i) => String(h || `Column_${i + 1}`).trim());

  // Build columns->index map
  const headerColMap = {};
  headers.forEach((h, i) => { headerColMap[h] = i; });

  const rows = sheet.raw.slice(headerIdx + 1).map((r, idx) => {
    const sheetRowZeroIdx = idx + headerIdx + 1; // 0-indexed within the sheet
    const obj = { __row: sheetRowZeroIdx + 1, __linkRow: sheetRowZeroIdx, __hyperlinks: {} };
    headers.forEach((h, i) => {
      obj[h] = r[i] === undefined ? "" : r[i];
      // attach hyperlink if present
      const linkKey = `${sheetRowZeroIdx}__${i}`;
      if (sheet.hyperlinks?.[linkKey]) {
        obj.__hyperlinks[h] = sheet.hyperlinks[linkKey];
      }
    });
    return obj;
  }).filter((r) => Object.entries(r).some(([k, v]) =>
    !k.startsWith("__") && !isEmpty(v)
  ));
  return { headers, rows, hyperlinks: sheet.hyperlinks || {} };
};

// ═════════════════════════════════════════════════════════════════════════════
// COLUMN PROFILING
// ═════════════════════════════════════════════════════════════════════════════

const inferColumnType = (header, samples) => {
  const h = header.toLowerCase();
  const nonEmpty = samples.filter((s) => !isEmpty(s)).map(String);
  if (nonEmpty.length === 0) return { type: "unknown", confidence: 0 };

  // Header-driven (high confidence)
  if (/^e?-?mail$|email|e-mail/.test(h)) return { type: "email", confidence: 0.96 };
  if (/phone|mobile|cell|telephone|tel\b|contact.no/.test(h)) return { type: "phone", confidence: 0.92 };
  if (/linkedin/.test(h)) return { type: "linkedin", confidence: 0.96 };
  if (/website|url|domain|web.?site|company.?site/.test(h) && !/source/.test(h)) return { type: "url", confidence: 0.92 };
  if (/source|proof|reference.?url|ref.?link/.test(h)) return { type: "source_url", confidence: 0.92 };
  if (/zip|postal|pincode|postcode/.test(h)) return { type: "zip", confidence: 0.88 };
  if (/country/.test(h)) return { type: "country", confidence: 0.88 };
  if (/state|province|region/.test(h)) return { type: "state", confidence: 0.85 };
  if (/city|town/.test(h)) return { type: "city", confidence: 0.85 };
  if (/address|street/.test(h)) return { type: "address", confidence: 0.85 };
  if (/industry|sector|vertical/.test(h)) return { type: "industry", confidence: 0.88 };
  if (/employee|company.?size|head.?count|emp.?count/.test(h)) return { type: "emp_size", confidence: 0.9 };
  if (/revenue|turnover|annual.?sales/.test(h)) return { type: "revenue", confidence: 0.9 };
  if (/title|position|role|designation|job.?title/.test(h)) return { type: "jobtitle", confidence: 0.9 };
  if (/(^|\s)company|organi[sz]ation|firm|account.?name/.test(h) && !/email|website|domain|industry|comment/.test(h)) return { type: "company", confidence: 0.88 };
  if (/comment|note|remark|description/.test(h)) return { type: "comment", confidence: 0.85 };
  if (/first.?name|fname/.test(h)) return { type: "first_name", confidence: 0.92 };
  if (/last.?name|lname|surname/.test(h)) return { type: "last_name", confidence: 0.92 };
  if (/full.?name|contact.?name|person|^name$/.test(h)) return { type: "person_name", confidence: 0.85 };

  // Sample-driven fallback
  const matches = (re) => nonEmpty.filter((v) => re.test(v)).length / nonEmpty.length;
  if (matches(RX.email) > 0.6) return { type: "email", confidence: 0.78 };
  if (matches(RX.linkedinAny) > 0.6) return { type: "linkedin", confidence: 0.78 };
  if (matches(RX.url) > 0.6) return { type: "url", confidence: 0.72 };
  if (matches(RX.urlLoose) > 0.6) return { type: "url", confidence: 0.65 };
  if (matches(RX.phone) > 0.6) return { type: "phone", confidence: 0.7 };
  return { type: "text", confidence: 0.4 };
};

const profileColumns = (headers, rows) => {
  return headers.map((h) => {
    const samples = rows.slice(0, 200).map((r) => r[h]);
    const filled = samples.filter((s) => !isEmpty(s)).length;
    const totalNonEmpty = rows.filter((r) => !isEmpty(r[h])).length;
    const fillRate = rows.length === 0 ? 0 : totalNonEmpty / rows.length;
    const inferred = inferColumnType(h, samples);
    // Detect hyperlinked-cell rate (for source/url columns)
    const linked = rows.filter((r) => r.__hyperlinks?.[h]).length;
    return {
      header: h,
      type: inferred.type,
      typeConfidence: inferred.confidence,
      fillRate,
      filledCount: totalNonEmpty,
      hyperlinkedCount: linked,
      hyperlinkRate: rows.length === 0 ? 0 : linked / rows.length,
      isFullyEmpty: totalNonEmpty === 0,
    };
  });
};

// ═════════════════════════════════════════════════════════════════════════════
// B2B INTELLIGENCE: DECISION-MAKER + INDUSTRY KNOWLEDGE
// ═════════════════════════════════════════════════════════════════════════════

const DM_TIERS = [
  { tier: "CXO",       weight: 5, patterns: [/\b(ceo|cfo|cto|coo|cmo|cio|cso|cro|chro|cdo|cpo|cco|cxo|cbo|clo)\b/i, /chief\s+\w+\s+officer/i, /chief\s+(executive|operating|technology|financial|marketing|information|security|revenue|product|people|legal|data|strategy|growth|business|sales)\b/i] },
  { tier: "Founder",   weight: 5, patterns: [/\b(founder|co.?founder|owner|proprietor|managing partner|managing director|md)\b/i] },
  { tier: "President",  weight: 5, patterns: [/\b(president|chairman|chairperson|board member)\b/i] },
  { tier: "VP",        weight: 4, patterns: [/\bvp\b|\bvice president|\bsvp\b|\bevp\b|\bavp\b/i] },
  { tier: "Director",  weight: 4, patterns: [/\b(director|head of|head,)\b/i] },
  { tier: "Manager",   weight: 3, patterns: [/\b(senior manager|principal|lead|team lead|group lead|practice lead|manager,)\b/i] },
  { tier: "JuniorMgr", weight: 2, patterns: [/\bmanager\b/i] },
  { tier: "IC",        weight: 1, patterns: [/\b(specialist|coordinator|analyst|associate|consultant|engineer|developer|representative|rep|executive|officer|administrator|admin|assistant)\b/i] },
  { tier: "Entry",     weight: 0, patterns: [/\b(intern|trainee|junior|jr|fresher|apprentice)\b/i] },
];

const classifyJobTitle = (title) => {
  if (!title) return { tier: "Unknown", weight: 0 };
  const s = String(title).toLowerCase();
  for (const t of DM_TIERS) {
    for (const p of t.patterns) if (p.test(s)) return { tier: t.tier, weight: t.weight };
  }
  return { tier: "Other", weight: 1 };
};

const INDUSTRY_NORMALIZATION = {
  "it": "Information Technology",
  "i.t.": "Information Technology",
  "information technology": "Information Technology",
  "software": "Software / SaaS",
  "saas": "Software / SaaS",
  "tech": "Technology",
  "technology": "Technology",
  "fintech": "Financial Services",
  "finance": "Financial Services",
  "financial services": "Financial Services",
  "banking": "Banking",
  "insurance": "Insurance",
  "healthcare": "Healthcare",
  "health care": "Healthcare",
  "medical": "Healthcare",
  "pharma": "Pharmaceuticals",
  "pharmaceutical": "Pharmaceuticals",
  "manufacturing": "Manufacturing",
  "retail": "Retail",
  "ecommerce": "E-commerce",
  "e-commerce": "E-commerce",
  "education": "Education",
  "edtech": "Education",
  "real estate": "Real Estate",
  "construction": "Construction",
  "logistics": "Logistics & Supply Chain",
  "supply chain": "Logistics & Supply Chain",
  "hospitality": "Hospitality",
  "travel": "Travel & Tourism",
  "media": "Media & Entertainment",
  "entertainment": "Media & Entertainment",
  "advertising": "Advertising & Marketing",
  "marketing": "Advertising & Marketing",
  "consulting": "Consulting",
  "legal": "Legal Services",
  "energy": "Energy & Utilities",
  "utilities": "Energy & Utilities",
  "automotive": "Automotive",
  "telecommunications": "Telecommunications",
  "telecom": "Telecommunications",
  "non-profit": "Non-profit",
  "nonprofit": "Non-profit",
  "government": "Government",
  "agriculture": "Agriculture",
};

const normalizeIndustry = (raw) => {
  if (!raw) return null;
  const k = String(raw).trim().toLowerCase();
  if (INDUSTRY_NORMALIZATION[k]) return INDUSTRY_NORMALIZATION[k];
  // partial match
  for (const [needle, full] of Object.entries(INDUSTRY_NORMALIZATION)) {
    if (k.includes(needle)) return full;
  }
  return raw; // unknown — return as-is
};

// ═════════════════════════════════════════════════════════════════════════════
// VALIDATION ENGINE — RULE-BASED, FAST, QC-ALIGNED
// Order matters: column-level checks short-circuit row-level for empty columns.
// ═════════════════════════════════════════════════════════════════════════════

const buildIssue = (qcType, override = {}) => ({
  code: qcType.code,
  category: qcType.name,
  group: qcType.group,
  severity: qcType.severity,
  defaultFix: qcType.fix,
  source: "rule",
  ...override,
});

// Determine effective severity given mandatory configuration
const effectiveSeverity = (qcCode, columnHeader, columnType, mandatorySet) => {
  // Missing-data variants flip based on mandatory status
  if (qcCode === "EMAIL_NOT_FOUND")    return mandatorySet.has("email") ? "major" : "minor";
  if (qcCode === "LINKEDIN_MISSING")   return mandatorySet.has("linkedin") ? "major" : "minor";
  if (qcCode === "SOURCE_URL_MISSING") return mandatorySet.has("source url") ? "major" : "minor";
  if (qcCode === "COMMENT_MISSING")    return mandatorySet.has("comment") ? "major" : "minor";
  if (qcCode === "LEAD_NOT_FOUND")     return mandatorySet.has("first name") || mandatorySet.has("full name") ? "major" : "minor";
  return QC[qcCode]?.severity || "minor";
};

// ── EMAIL VALIDATORS ──
const validateEmails = (rows, columnProfiles, mandatorySet) => {
  const issues = [];
  const emailCols = columnProfiles.filter((c) => c.type === "email" && !c.isFullyEmpty);
  if (emailCols.length === 0) return issues;

  // Duplicate detection
  const seen = new Map();
  const websiteCol = columnProfiles.find((c) => c.type === "url" && !c.isFullyEmpty)?.header;

  for (const col of emailCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      const isMandatory = mandatorySet.has("email") || mandatorySet.has(col.header.toLowerCase());

      if (isEmpty(raw)) {
        if (isMandatory) {
          issues.push(buildIssue(QC.EMAIL_NOT_FOUND, {
            row: row.__row, column: col.header,
            description: `Email is missing in mandatory column "${col.header}"`,
            severity: effectiveSeverity("EMAIL_NOT_FOUND", col.header, col.type, mandatorySet),
          }));
        }
        continue;
      }

      // Format check
      if (!RX.email.test(raw)) {
        issues.push(buildIssue(QC.INVALID_EMAIL, {
          row: row.__row, column: col.header,
          description: `Email "${raw.slice(0, 70)}" failed format validation`,
        }));
        continue; // can't run further checks on a malformed email
      }

      // Test/placeholder local-part
      const local = raw.split("@")[0];
      if (RX.testEmailLocal.test(local)) {
        issues.push(buildIssue(QC.WRONG_EMAIL, {
          row: row.__row, column: col.header,
          description: `Email "${raw}" looks like a generic/test address (local part: ${local})`,
        }));
      }

      // Duplicate
      const key = raw.toLowerCase();
      if (seen.has(key)) {
        issues.push(buildIssue(QC.DUPLICATE_LEAD, {
          row: row.__row, column: col.header,
          description: `Duplicate email — also appears in row ${seen.get(key)}`,
        }));
      } else {
        seen.set(key, row.__row);
      }

      // Domain mismatch with company website (B2B)
      if (websiteCol) {
        const emailDomain = extractDomain(raw);
        const webDomain = extractDomain(row[websiteCol]);
        if (webDomain && !isFreeEmailDomain(emailDomain) && !isFreeEmailDomain(webDomain)) {
          if (emailDomain !== webDomain && coreDomain(emailDomain) !== coreDomain(webDomain)) {
            issues.push(buildIssue(QC.DOMAIN_MISMATCH, {
              row: row.__row, column: col.header,
              description: `Email domain "${emailDomain}" doesn't match website domain "${webDomain}"`,
            }));
          }
        } else if (webDomain && isFreeEmailDomain(emailDomain) && row[websiteCol]) {
          // Free email when company has its own domain
          issues.push(buildIssue(QC.DOMAIN_MISMATCH, {
            row: row.__row, column: col.header,
            description: `Free-email "${emailDomain}" used despite company domain "${webDomain}" being available`,
            severity: "minor", // softer because not always wrong
          }));
        }
      }

      // Name vs email coherence (uses adjacent name columns)
      const nameCols = columnProfiles.filter((c) =>
        ["first_name","last_name","person_name"].includes(c.type) && !c.isFullyEmpty
      );
      if (nameCols.length > 0) {
        const fullName = nameCols.map((nc) => row[nc.header]).filter(Boolean).join(" ");
        if (fullName && !isFreeEmailDomain(extractDomain(raw)) === false || fullName) {
          // Only flag when local part has letters (skip very generic locals)
          const localTokens = local.toLowerCase().replace(/[._\-0-9]/g, " ").split(/\s+/).filter((x) => x.length >= 3);
          if (localTokens.length > 0) {
            const nameTokens = tokenize(fullName);
            const hasOverlap = localTokens.some((lt) => nameTokens.some((nt) => nt.startsWith(lt) || lt.startsWith(nt)));
            // Only flag if the name tokens look like real names (≥2 tokens, alpha) and no overlap
            if (!hasOverlap && nameTokens.length >= 2 && nameTokens.every((t) => /^[a-z]+$/.test(t))) {
              issues.push(buildIssue(QC.WRONG_EMAIL, {
                row: row.__row, column: col.header,
                description: `Email "${raw}" doesn't appear to match contact name "${fullName}"`,
                severity: "minor", // soft signal — can be correct for personal emails
                source: "heuristic",
              }));
            }
          }
        }
      }
    }
  }
  return issues;
};

// ── PHONE VALIDATORS ──
const validatePhones = (rows, columnProfiles, mandatorySet) => {
  const issues = [];
  const phoneCols = columnProfiles.filter((c) => c.type === "phone" && !c.isFullyEmpty);
  for (const col of phoneCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        if (mandatorySet.has("phone")) {
          issues.push(buildIssue(QC.WRONG_PHONE, {
            row: row.__row, column: col.header,
            description: `Phone is missing in mandatory column "${col.header}"`,
            severity: "major",
          }));
        }
        continue;
      }
      if (RX.placeholder.test(raw)) {
        issues.push(buildIssue(QC.WRONG_PHONE, {
          row: row.__row, column: col.header,
          description: `Phone field contains a placeholder value: "${raw}"`,
        }));
        continue;
      }
      const digits = raw.replace(/\D/g, "");
      if (digits.length < 7 || digits.length > 15) {
        issues.push(buildIssue(QC.WRONG_PHONE, {
          row: row.__row, column: col.header,
          description: `Phone "${raw}" has ${digits.length} digits — should be 7–15`,
        }));
        continue;
      }
      if (!RX.phone.test(raw)) {
        issues.push(buildIssue(QC.WRONG_PHONE, {
          row: row.__row, column: col.header,
          description: `Phone "${raw}" failed format validation`,
        }));
      }
    }
  }
  return issues;
};

// ── URL / WEBSITE VALIDATORS (HYPERLINK-AWARE) ──
const validateUrls = (rows, columnProfiles, mandatorySet) => {
  const issues = [];
  const urlCols = columnProfiles.filter((c) => c.type === "url" && !c.isFullyEmpty);
  const sourceCols = columnProfiles.filter((c) => c.type === "source_url" && !c.isFullyEmpty);

  // Company website columns — strict
  for (const col of urlCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      const link = row.__hyperlinks?.[col.header];

      // If there's a hyperlink, treat it as the URL even if display is plain text
      const effective = link || raw;

      if (isEmpty(effective)) continue;

      // Hyperlink present? Validate the link target itself
      if (link) {
        if (!RX.url.test(link) && !RX.urlLoose.test(link)) {
          issues.push(buildIssue(QC.WRONG_COMPANY_WEBSITE, {
            row: row.__row, column: col.header,
            description: `Hyperlink target "${link}" is not a valid URL`,
          }));
        }
        continue; // hyperlink valid → skip plain-text checks
      }

      // Plain text only — looser acceptance
      const candidate = effective.startsWith("http") ? effective : `https://${effective}`;
      if (!RX.url.test(candidate) && !RX.urlLoose.test(effective)) {
        issues.push(buildIssue(QC.WRONG_COMPANY_WEBSITE, {
          row: row.__row, column: col.header,
          description: `Website "${raw}" failed URL structure check`,
        }));
      }
    }
  }

  // Source URL columns — only flag truly empty plain text without hyperlink
  for (const col of sourceCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      const link = row.__hyperlinks?.[col.header];
      if (link) continue; // hyperlinked → valid, no flag

      if (isEmpty(raw)) {
        if (mandatorySet.has("source url")) {
          issues.push(buildIssue(QC.SOURCE_URL_MISSING, {
            row: row.__row, column: col.header,
            description: `Source URL is missing (mandatory)`,
            severity: "major",
          }));
        } else {
          issues.push(buildIssue(QC.SOURCE_URL_MISSING, {
            row: row.__row, column: col.header,
            description: `Source URL is missing`,
            severity: "minor",
          }));
        }
      } else if (!RX.url.test(raw) && !RX.urlLoose.test(raw)) {
        issues.push(buildIssue(QC.FORMAT_ISSUE, {
          row: row.__row, column: col.header,
          description: `Source URL "${raw}" appears malformed (no hyperlink either)`,
        }));
      }
    }
  }
  return issues;
};

// ── LINKEDIN VALIDATORS ──
const validateLinkedIn = (rows, columnProfiles, mandatorySet) => {
  const issues = [];
  const liCols = columnProfiles.filter((c) => c.type === "linkedin" && !c.isFullyEmpty);

  for (const col of liCols) {
    const isCompanyCol = /company/i.test(col.header);
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      const link = row.__hyperlinks?.[col.header];
      const effective = link || raw;

      if (isEmpty(effective)) {
        if (mandatorySet.has("linkedin")) {
          issues.push(buildIssue(QC.LINKEDIN_MISSING, {
            row: row.__row, column: col.header,
            description: `LinkedIn URL is missing (mandatory)`,
            severity: "major",
          }));
        }
        // optional missing → not flagged unless intro says otherwise
        continue;
      }

      // If hyperlinked → only check that it's a linkedin link
      if (link) {
        if (!RX.linkedinAny.test(link)) {
          issues.push(buildIssue(QC.WRONG_LINKEDIN, {
            row: row.__row, column: col.header,
            description: `Hyperlink "${link}" is not a LinkedIn URL`,
          }));
        }
        continue;
      }

      // Plain text — strict pattern check
      const goodPerson = RX.linkedinPerson.test(effective);
      const goodCompany = RX.linkedinCompany.test(effective);
      if (!goodPerson && !goodCompany) {
        if (RX.linkedinAny.test(effective)) {
          issues.push(buildIssue(QC.LINKEDIN_FORMAT, {
            row: row.__row, column: col.header,
            description: `LinkedIn URL "${effective.slice(0, 80)}" has formatting issues but profile may exist`,
          }));
        } else {
          issues.push(buildIssue(QC.WRONG_LINKEDIN, {
            row: row.__row, column: col.header,
            description: `Value "${effective.slice(0, 80)}" is not a recognizable LinkedIn URL`,
          }));
        }
        continue;
      }

      // person vs company column mismatch
      if (isCompanyCol && goodPerson) {
        issues.push(buildIssue(QC.WRONG_LINKEDIN, {
          row: row.__row, column: col.header,
          description: `Personal LinkedIn URL placed in company-LinkedIn column`,
        }));
      } else if (!isCompanyCol && goodCompany && !/(company|firm)/i.test(col.header)) {
        // person-name LinkedIn column has a /company/ URL
        issues.push(buildIssue(QC.WRONG_LINKEDIN, {
          row: row.__row, column: col.header,
          description: `Company LinkedIn URL placed in personal-LinkedIn column`,
        }));
      }
    }
  }
  return issues;
};

// ── JOB TITLE / DECISION-MAKER VALIDATORS ──
const validateJobTitles = (rows, columnProfiles, mandatorySet, projectTargetTier = null) => {
  const issues = [];
  const titleCols = columnProfiles.filter((c) => c.type === "jobtitle" && !c.isFullyEmpty);

  for (const col of titleCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        if (mandatorySet.has("title") || mandatorySet.has("job title") || mandatorySet.has("designation")) {
          issues.push(buildIssue(QC.LEAD_NOT_FOUND, {
            row: row.__row, column: col.header,
            description: `Job title missing (mandatory)`,
            severity: "major",
          }));
        }
        continue;
      }
      if (RX.placeholder.test(raw)) {
        issues.push(buildIssue(QC.WRONG_CONTACT, {
          row: row.__row, column: col.header,
          description: `Job title is a placeholder: "${raw}"`,
        }));
        continue;
      }

      const cls = classifyJobTitle(raw);
      // If project targets decision-makers and we found an entry-level → flag
      if (projectTargetTier === "decision_maker" && cls.weight <= 1) {
        issues.push(buildIssue(QC.WRONG_CONTACT, {
          row: row.__row, column: col.header,
          description: `Title "${raw}" classified as ${cls.tier} — project targets decision-makers`,
          severity: "major",
        }));
      }

      // Format issues
      if (hasAllCapsOrAllLower(raw)) {
        issues.push(buildIssue(QC.CAPITALIZATION, {
          row: row.__row, column: col.header,
          description: `Title "${raw}" uses non-standard capitalization`,
        }));
      }
      if (hasExtraSpace(raw)) {
        issues.push(buildIssue(QC.EXTRA_SPACE, {
          row: row.__row, column: col.header,
          description: `Title contains extra spaces`,
        }));
      }
    }
  }
  return issues;
};

// ── INDUSTRY VALIDATORS ──
const validateIndustry = (rows, columnProfiles, mandatorySet) => {
  const issues = [];
  const indCols = columnProfiles.filter((c) => c.type === "industry" && !c.isFullyEmpty);
  for (const col of indCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        if (mandatorySet.has("industry")) {
          issues.push(buildIssue(QC.WRONG_INDUSTRY, {
            row: row.__row, column: col.header,
            description: `Industry missing (mandatory)`,
            severity: "major",
          }));
        }
        continue;
      }
      if (RX.placeholder.test(raw)) {
        issues.push(buildIssue(QC.WRONG_INDUSTRY, {
          row: row.__row, column: col.header,
          description: `Industry is a placeholder: "${raw}"`,
        }));
        continue;
      }
      if (hasAllCapsOrAllLower(raw)) {
        issues.push(buildIssue(QC.CAPITALIZATION, {
          row: row.__row, column: col.header,
          description: `Industry "${raw}" uses non-standard capitalization`,
        }));
      }
      if (hasExtraSpace(raw)) {
        issues.push(buildIssue(QC.EXTRA_SPACE, {
          row: row.__row, column: col.header,
          description: `Industry contains extra spaces`,
        }));
      }
    }
  }
  return issues;
};

// ── COMPANY / NAME / LOCATION VALIDATORS ──
const validateCompanyAndContact = (rows, columnProfiles, mandatorySet) => {
  const issues = [];

  const companyCols = columnProfiles.filter((c) => c.type === "company" && !c.isFullyEmpty);
  const websiteCols = columnProfiles.filter((c) => c.type === "url" && !c.isFullyEmpty);
  const empSizeCols = columnProfiles.filter((c) => c.type === "emp_size" && !c.isFullyEmpty);
  const countryCols = columnProfiles.filter((c) => c.type === "country" && !c.isFullyEmpty);
  const cityCols    = columnProfiles.filter((c) => c.type === "city" && !c.isFullyEmpty);
  const stateCols   = columnProfiles.filter((c) => c.type === "state" && !c.isFullyEmpty);
  const addressCols = columnProfiles.filter((c) => c.type === "address" && !c.isFullyEmpty);
  const nameCols    = columnProfiles.filter((c) => ["first_name","last_name","person_name"].includes(c.type) && !c.isFullyEmpty);
  const commentCols = columnProfiles.filter((c) => c.type === "comment");

  // Company name checks
  for (const col of companyCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        if (mandatorySet.has("company") || mandatorySet.has("company name")) {
          issues.push(buildIssue(QC.WRONG_COMPANY_NAME, {
            row: row.__row, column: col.header,
            description: `Company name missing (mandatory)`,
            severity: "major",
          }));
        }
        continue;
      }
      if (RX.placeholder.test(raw)) {
        issues.push(buildIssue(QC.WRONG_COMPANY_NAME, {
          row: row.__row, column: col.header,
          description: `Company name is a placeholder: "${raw}"`,
        }));
        continue;
      }
      // Looks like an email or URL pasted in?
      if (raw.includes("@") || RX.urlLoose.test(raw)) {
        issues.push(buildIssue(QC.COPY_PASTE, {
          row: row.__row, column: col.header,
          description: `Company column contains an email/URL — possible copy-paste error`,
          severity: "major",
        }));
        continue;
      }
      if (hasAllCapsOrAllLower(raw)) {
        issues.push(buildIssue(QC.CAPITALIZATION, {
          row: row.__row, column: col.header,
          description: `Company "${raw.slice(0,60)}" uses non-standard capitalization`,
        }));
      }
      if (hasExtraSpace(raw)) {
        issues.push(buildIssue(QC.EXTRA_SPACE, {
          row: row.__row, column: col.header,
          description: `Company name contains extra spaces`,
        }));
      }
    }
  }

  // Employee size checks (looking for unreasonable values)
  for (const col of empSizeCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) continue;
      // Allow "10-50" or "200+" or "1,500"
      const numeric = raw.replace(/[^0-9\-+]/g, "");
      if (!numeric || /^[a-z]/i.test(raw.replace(/\s/g, ""))) {
        issues.push(buildIssue(QC.WRONG_EMPLOYEE_SIZE, {
          row: row.__row, column: col.header,
          description: `Employee size "${raw}" is not a recognizable size value`,
        }));
      }
    }
  }

  // Country checks (very light — flag obviously wrong shapes)
  for (const col of countryCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        if (mandatorySet.has("country")) {
          issues.push(buildIssue(QC.WRONG_LOCATION, {
            row: row.__row, column: col.header,
            description: `Country missing (mandatory)`,
            severity: "major",
          }));
        }
        continue;
      }
      if (raw.length < 2 || /\d/.test(raw) || raw.includes("@")) {
        issues.push(buildIssue(QC.WRONG_LOCATION, {
          row: row.__row, column: col.header,
          description: `Country "${raw}" appears malformed`,
        }));
      }
      if (hasExtraSpace(raw)) {
        issues.push(buildIssue(QC.EXTRA_SPACE, {
          row: row.__row, column: col.header,
          description: `Country contains extra spaces`,
        }));
      }
    }
  }

  // City / state / address light checks
  for (const col of [...cityCols, ...stateCols]) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) continue;
      if (raw.includes("@") || RX.urlLoose.test(raw)) {
        issues.push(buildIssue(QC.COPY_PASTE, {
          row: row.__row, column: col.header,
          description: `${col.header} contains an email/URL — copy-paste error suspected`,
          severity: "major",
        }));
      }
      if (hasExtraSpace(raw)) {
        issues.push(buildIssue(QC.EXTRA_SPACE, {
          row: row.__row, column: col.header,
          description: `${col.header} contains extra spaces`,
        }));
      }
    }
  }

  // Address completeness check (heuristic: <12 chars without commas → likely incomplete)
  for (const col of addressCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) continue;
      if (raw.length < 10 && !/\d/.test(raw)) {
        issues.push(buildIssue(QC.ADDRESS_INCOMPLETE, {
          row: row.__row, column: col.header,
          description: `Address "${raw}" looks incomplete`,
        }));
      }
    }
  }

  // Name copy-paste detection (email/URL in a name column)
  for (const col of nameCols) {
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        const isMandatory =
          (col.type === "first_name" && mandatorySet.has("first name")) ||
          (col.type === "last_name" && mandatorySet.has("last name")) ||
          (col.type === "person_name" && (mandatorySet.has("full name") || mandatorySet.has("first name")));
        if (isMandatory) {
          issues.push(buildIssue(QC.LEAD_NOT_FOUND, {
            row: row.__row, column: col.header,
            description: `${col.header} missing (mandatory)`,
            severity: "major",
          }));
        }
        continue;
      }
      if (raw.includes("@") || RX.urlLoose.test(raw)) {
        issues.push(buildIssue(QC.COPY_PASTE, {
          row: row.__row, column: col.header,
          description: `Name column contains email/URL — copy-paste error suspected`,
          severity: "major",
        }));
      } else if (/\d{3,}/.test(raw)) {
        issues.push(buildIssue(QC.COPY_PASTE, {
          row: row.__row, column: col.header,
          description: `Name column contains digits — possible misplacement`,
        }));
      }
      if (hasAllCapsOrAllLower(raw)) {
        issues.push(buildIssue(QC.CAPITALIZATION, {
          row: row.__row, column: col.header,
          description: `Name "${raw}" uses non-standard capitalization`,
        }));
      }
      if (hasExtraSpace(raw)) {
        issues.push(buildIssue(QC.EXTRA_SPACE, {
          row: row.__row, column: col.header,
          description: `Name contains extra spaces`,
        }));
      }
    }
  }

  // Comment column checks
  for (const col of commentCols) {
    if (col.isFullyEmpty) continue; // handled at column level
    for (const row of rows) {
      const raw = cleanStr(row[col.header]);
      if (isEmpty(raw)) {
        if (mandatorySet.has("comment")) {
          issues.push(buildIssue(QC.COMMENT_MISSING, {
            row: row.__row, column: col.header,
            description: `Comment field is empty (mandatory per project)`,
            severity: "major",
          }));
        }
      }
    }
  }

  return issues;
};


// ── ORCHESTRATOR ──
const runQCValidation = (rows, columnProfiles, config) => {
  const mandatorySet = new Set([
    ...(config.mandatoryFields || []).map((f) => f.toLowerCase()),
    ...(config.requiredFields || []).map((f) => f.toLowerCase()),
  ]);

  const issues = [];

  // Column-level: fully empty columns get a single issue, no row-level reporting
  const emptyColumnHeaders = new Set(columnProfiles.filter((c) => c.isFullyEmpty).map((c) => c.header));
  for (const c of columnProfiles) {
    if (c.isFullyEmpty) {
      const isMandatory = mandatorySet.has(c.header.toLowerCase()) ||
        ["email","phone","linkedin","company","first name","last name","industry"].some((m) =>
          c.header.toLowerCase().includes(m) && mandatorySet.has(m)
        );
      issues.push(buildIssue(QC.COLUMN_FULLY_EMPTY, {
        row: 0,
        column: c.header,
        description: `Column "${c.header}" is 100% empty across ${rows.length} rows`,
        severity: isMandatory ? "major" : "minor",
        scope: "column",
      }));
    }
  }

  // Row-level validators (skip empty columns automatically — they're filtered above)
  issues.push(...validateEmails(rows, columnProfiles, mandatorySet));
  issues.push(...validatePhones(rows, columnProfiles, mandatorySet));
  issues.push(...validateUrls(rows, columnProfiles, mandatorySet));
  issues.push(...validateLinkedIn(rows, columnProfiles, mandatorySet));
  issues.push(...validateJobTitles(rows, columnProfiles, mandatorySet, config.targetTier));
  issues.push(...validateIndustry(rows, columnProfiles, mandatorySet));
  issues.push(...validateCompanyAndContact(rows, columnProfiles, mandatorySet));

  // Filter out anything erroneously generated for empty columns
  return issues.filter((iss) => !emptyColumnHeaders.has(iss.column) || iss.code === "COLUMN_FULLY_EMPTY");
};

// ═════════════════════════════════════════════════════════════════════════════
// AI VALIDATION (focused, opt-in, conservative)
// Only flags HIGH-CONFIDENCE semantic issues — does not duplicate rule-based checks.
// ═════════════════════════════════════════════════════════════════════════════

const callClaude = async ({ system, user, useWebSearch = false, maxTokens = 1000 }) => {
  const body = {
    model: "claude-sonnet-4-20250514",
    max_tokens: maxTokens,
    messages: [{ role: "user", content: user }],
  };
  if (system) body.system = system;
  if (useWebSearch) body.tools = [{ type: "web_search_20250305", name: "web_search" }];
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!res.ok) {
    const txt = await res.text();
    throw new Error(`API error ${res.status}: ${txt}`);
  }
  const data = await res.json();
  return (data.content || []).filter((c) => c.type === "text").map((c) => c.text).join("\n");
};

const safeJSONParse = (text) => {
  if (!text) return null;
  let cleaned = text.replace(/```json\s*/gi, "").replace(/```\s*$/g, "").trim();
  const startObj = cleaned.indexOf("{");
  const startArr = cleaned.indexOf("[");
  let start = -1;
  if (startObj === -1) start = startArr;
  else if (startArr === -1) start = startObj;
  else start = Math.min(startObj, startArr);
  if (start === -1) return null;
  cleaned = cleaned.slice(start);
  for (let i = cleaned.length; i > start; i--) {
    try { return JSON.parse(cleaned.slice(0, i)); } catch (e) {}
  }
  return null;
};

const QC_CODE_LIST = [
  "WRONG_EMAIL", "WRONG_CONTACT", "COMPANY_NOT_RELEVANT", "WRONG_INDUSTRY",
  "WRONG_COMPANY_NAME", "INCORRECT_DETAILS", "COPY_PASTE", "WRONG_LINKEDIN",
];

const runAIContextualValidation = async ({ rows, columnProfiles, projectContext, onProgress }) => {
  const issues = [];
  const recommendations = [];
  const BATCH_SIZE = 15;

  // Use only the most context-rich columns
  const targetTypes = ["email","company","jobtitle","industry","linkedin","first_name","last_name","person_name","comment","url"];
  const relevantHeaders = columnProfiles
    .filter((c) => targetTypes.includes(c.type) && !c.isFullyEmpty)
    .map((c) => c.header);
  if (relevantHeaders.length === 0) return { issues, recommendations };

  const totalBatches = Math.ceil(rows.length / BATCH_SIZE);
  for (let b = 0; b < totalBatches; b++) {
    const batch = rows.slice(b * BATCH_SIZE, (b + 1) * BATCH_SIZE);
    const compactRows = batch.map((r) => {
      const out = { row: r.__row };
      relevantHeaders.forEach((h) => { out[h] = String(r[h] ?? "").slice(0, 140); });
      return out;
    });

    const system = `You are a senior B2B Quality Control auditor. Identify ONLY high-confidence SEMANTIC errors that rule-based validation cannot catch. Do NOT flag formatting, missing fields, or duplicates — those are handled separately. Focus exclusively on:

- Person name vs email mismatch (e.g., contact "Maria Garcia" with email "john.smith@xyz.com")
- Company name vs industry implausibility (e.g., "Citibank" listed under "Agriculture")
- Title vs department contradictions (e.g., "Head of Marketing" in Engineering team for an engineering-only ICP)
- Suspicious / fake / placeholder data (gibberish company names, test data leakage)
- LinkedIn slug vs person name mismatch
- Wrong-person flag: title is clearly not a decision-maker if the project requires DMs

Use ONE of these category codes per issue:
WRONG_EMAIL, WRONG_CONTACT, COMPANY_NOT_RELEVANT, WRONG_INDUSTRY, WRONG_COMPANY_NAME, INCORRECT_DETAILS, COPY_PASTE, WRONG_LINKEDIN

Return STRICT JSON ONLY:
{"issues":[{"row":NUMBER,"column":"NAME","code":"CODE","severity":"major|minor","description":"...","fix":"..."}],"patterns":["observation"]}
If nothing concrete to flag, return {"issues":[],"patterns":[]}.`;

    const user = `Project context:
${(projectContext || "").slice(0, 1500)}

Records (batch ${b + 1}/${totalBatches}):
${JSON.stringify(compactRows, null, 2)}`;

    try {
      const text = await callClaude({ system, user, maxTokens: 1200 });
      const parsed = safeJSONParse(text);
      if (parsed && Array.isArray(parsed.issues)) {
        for (const iss of parsed.issues) {
          const code = QC_CODE_LIST.includes(iss.code) ? iss.code : "INCORRECT_DETAILS";
          const qc = QC[code] || QC.INCORRECT_DETAILS;
          issues.push(buildIssue(qc, {
            row: Number(iss.row) || 0,
            column: iss.column || "(multiple)",
            severity: iss.severity === "major" ? "major" : iss.severity === "minor" ? "minor" : qc.severity,
            description: iss.description || qc.name,
            fix: iss.fix || qc.fix,
            source: "ai",
          }));
        }
      }
      if (parsed && Array.isArray(parsed.patterns)) {
        recommendations.push(...parsed.patterns);
      }
    } catch (e) {
      console.warn("AI batch failed:", e.message);
    }
    onProgress?.((b + 1) / totalBatches);
  }
  return { issues, recommendations };
};

const runExternalValidation = async ({ rows, columnProfiles, onProgress }) => {
  const issues = [];
  const companyCol = columnProfiles.find((c) => c.type === "company" && !c.isFullyEmpty)?.header;
  const urlCol = columnProfiles.find((c) => c.type === "url" && !c.isFullyEmpty)?.header;
  if (!companyCol && !urlCol) return { issues };

  const seen = new Map();
  for (const r of rows) {
    const key = `${(r[companyCol] || "").toString().trim().toLowerCase()}__${(r[urlCol] || "").toString().trim().toLowerCase()}`;
    if (key === "__" || seen.has(key)) continue;
    seen.set(key, r);
    if (seen.size >= 8) break;
  }
  const sample = [...seen.values()];

  for (let i = 0; i < sample.length; i++) {
    const r = sample[i];
    const company = (r[companyCol] || "").toString().trim();
    const url = (r[urlCol] || r.__hyperlinks?.[urlCol] || "").toString().trim();
    if (!company && !url) continue;

    const system = `You verify if a company is real and the website is reachable. Use web search briefly. Return STRICT JSON:
{"verified":true|false,"website_works":true|false|null,"confidence":"high|medium|low","note":"brief reason"}`;
    const user = `Verify this company exists and the website works:
Company: ${company}
${url ? `Website: ${url}` : ""}`;
    try {
      const text = await callClaude({ system, user, useWebSearch: true, maxTokens: 600 });
      const parsed = safeJSONParse(text);
      if (parsed && parsed.verified === false && parsed.confidence !== "low") {
        issues.push(buildIssue(QC.COMPANY_NOT_RELEVANT, {
          row: r.__row,
          column: companyCol || urlCol,
          description: `Could not verify company "${company}" — ${parsed.note || "no reliable web presence found"}`,
          severity: "major",
          source: "external",
        }));
      }
      if (parsed && parsed.website_works === false && url) {
        issues.push(buildIssue(QC.WEBSITE_NOT_WORKING, {
          row: r.__row,
          column: urlCol || companyCol,
          description: `Website "${url}" appears unreachable — ${parsed.note || ""}`,
          severity: "major",
          source: "external",
        }));
      }
    } catch (e) {
      console.warn("External check failed:", e.message);
    }
    onProgress?.((i + 1) / sample.length);
  }
  return { issues };
};

// ═════════════════════════════════════════════════════════════════════════════
// SCORING
// ═════════════════════════════════════════════════════════════════════════════

const computeScores = (issues, totalRows, columnProfiles) => {
  if (totalRows === 0) {
    return { accuracy: 0, completeness: 0, consistency: 0, reliability: 0, overall: 0 };
  }
  const major = issues.filter((i) => i.severity === "major" && i.code !== "COLUMN_FULLY_EMPTY").length;
  const minor = issues.filter((i) => i.severity === "minor").length;

  const formatLikeCodes = ["EXTRA_SPACE","CAPITALIZATION","SPELLING","FORMAT_ISSUE","LINKEDIN_FORMAT","ADDRESS_INCOMPLETE","ALIGNMENT_ISSUE"];
  const integrityCodes  = ["DUPLICATE_LEAD","COPY_PASTE","INCORRECT_DETAILS"];
  const externalCodes   = ["COMPANY_NOT_RELEVANT","WEBSITE_NOT_WORKING","LINKEDIN_NOT_ACCESS"];
  const missingCodes    = ["EMAIL_NOT_FOUND","LEAD_NOT_FOUND","LINKEDIN_MISSING","SOURCE_URL_MISSING","COMMENT_MISSING"];

  const formatting = issues.filter((i) => formatLikeCodes.includes(i.code)).length;
  const integrity  = issues.filter((i) => integrityCodes.includes(i.code)).length;
  const external   = issues.filter((i) => externalCodes.includes(i.code)).length;
  const missing    = issues.filter((i) => missingCodes.includes(i.code)).length;

  const accuracy = Math.max(0, 100 - ((major * 1.2 + minor * 0.35) * 100) / totalRows);
  const avgFill = columnProfiles.length === 0 ? 1 :
    columnProfiles.filter((c) => !c.isFullyEmpty).reduce((s, c) => s + c.fillRate, 0) /
    Math.max(1, columnProfiles.filter((c) => !c.isFullyEmpty).length);
  const completeness = Math.max(0, Math.min(100, avgFill * 100 - (missing * 100) / totalRows));
  const consistency = Math.max(0, 100 - ((formatting * 0.8) * 100) / totalRows);
  const reliability = Math.max(0, 100 - ((integrity * 1.5 + external * 2.5) * 100) / totalRows);

  const overall = (accuracy * 0.4 + completeness * 0.25 + consistency * 0.15 + reliability * 0.2);

  return {
    accuracy: Math.round(accuracy * 10) / 10,
    completeness: Math.round(completeness * 10) / 10,
    consistency: Math.round(consistency * 10) / 10,
    reliability: Math.round(reliability * 10) / 10,
    overall: Math.round(overall * 10) / 10,
  };
};

const ratingFromScore = (score) => {
  if (score >= 92) return { label: "Excellent", color: theme.forest, soft: theme.forestSoft };
  if (score >= 80) return { label: "Good", color: theme.teal, soft: theme.tealSoft };
  if (score >= 65) return { label: "Fair", color: theme.ochre, soft: theme.ochreSoft };
  return { label: "Needs Improvement", color: theme.oxblood, soft: theme.oxbloodSoft };
};

// ═════════════════════════════════════════════════════════════════════════════
// EXCEL EXPORT — 4-sheet operations-ready workbook
// ═════════════════════════════════════════════════════════════════════════════

const generateExcelReport = (r) => {
  const rating = ratingFromScore(r.scores.overall);
  const wb = XLSX.utils.book_new();

  // ── Sheet 1: Executive Summary ──
  const major = r.issues.filter((i) => i.severity === "major").length;
  const minor = r.issues.filter((i) => i.severity === "minor").length;
  const summaryAOA = [
    ["Quality Audit Report", ""],
    ["Project", r.projectName || ""],
    ["Source File", r.fileName || ""],
    ["Generated", new Date(r.timestamp).toLocaleString()],
    [],
    ["EXECUTIVE METRICS", ""],
    ["Total Records", r.totalRows],
    ["Total Errors", r.issues.length],
    ["Major Errors", major],
    ["Minor Errors", minor],
    ["Accuracy %", r.scores.accuracy],
    ["Completeness %", r.scores.completeness],
    ["Consistency %", r.scores.consistency],
    ["Reliability %", r.scores.reliability],
    ["Overall Quality Score", `${r.scores.overall} / 100`],
    ["Quality Rating", rating.label],
    [],
  ];
  if (r.aiSummary?.summary) {
    summaryAOA.push(["AUDITOR'S NOTE", ""]);
    summaryAOA.push([r.aiSummary.summary, ""]);
    summaryAOA.push([]);
  }
  if (r.aiSummary?.recommendations?.length) {
    summaryAOA.push(["KEY RECOMMENDATIONS", ""]);
    r.aiSummary.recommendations.forEach((rec, i) => summaryAOA.push([`${i + 1}.`, rec]));
  }
  const ws1 = XLSX.utils.aoa_to_sheet(summaryAOA);
  ws1["!cols"] = [{ wch: 30 }, { wch: 80 }];
  XLSX.utils.book_append_sheet(wb, ws1, "1. Executive Summary");

  // ── Sheet 2: Error Category Summary ──
  const grouped = {};
  for (const iss of r.issues) {
    if (!grouped[iss.category]) grouped[iss.category] = { major: 0, minor: 0, total: 0, group: iss.group };
    grouped[iss.category][iss.severity] = (grouped[iss.category][iss.severity] || 0) + 1;
    grouped[iss.category].total += 1;
  }
  const catRows = [["Error Type", "Group", "Major", "Minor", "Total Count", "Severity (default)"]];
  Object.entries(grouped)
    .sort((a, b) => b[1].total - a[1].total)
    .forEach(([name, v]) => {
      catRows.push([name, v.group || "", v.major || 0, v.minor || 0, v.total, (v.major >= v.minor ? "Major" : "Minor")]);
    });
  if (catRows.length === 1) catRows.push(["No errors found", "", 0, 0, 0, ""]);
  const ws2 = XLSX.utils.aoa_to_sheet(catRows);
  ws2["!cols"] = [{ wch: 36 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 14 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, ws2, "2. Error Categories");

  // ── Sheet 3: Row-Level Errors (excludes COLUMN_FULLY_EMPTY) ──
  const rowIssues = r.issues.filter((i) => i.code !== "COLUMN_FULLY_EMPTY");
  const rowHeader = ["Row #", "Column", "Error Type", "Severity", "Group", "Description", "Suggested Fix", "Source"];
  const rowAOA = [rowHeader];
  for (const iss of rowIssues) {
    rowAOA.push([
      iss.row, iss.column, iss.category,
      iss.severity === "major" ? "Major" : "Minor",
      iss.group || "",
      iss.description || "",
      iss.fix || iss.defaultFix || "",
      iss.source || "rule",
    ]);
  }
  if (rowIssues.length === 0) rowAOA.push(["—", "—", "No row-level errors found", "—", "—", "Dataset passed all row-level checks.", "—", "—"]);
  const ws3 = XLSX.utils.aoa_to_sheet(rowAOA);
  ws3["!cols"] = [{ wch: 8 }, { wch: 22 }, { wch: 28 }, { wch: 10 }, { wch: 12 }, { wch: 60 }, { wch: 50 }, { wch: 12 }];
  XLSX.utils.book_append_sheet(wb, ws3, "3. Row-Level Errors");

  // ── Sheet 4: Column-Level Insights ──
  const colHeader = ["Column", "Detected Type", "Status", "Fill Rate", "Hyperlinked %", "Total Issues", "Major", "Minor", "Health Score"];
  const colAOA = [colHeader];
  for (const c of r.columnProfiles) {
    const colIssues = r.issues.filter((i) => i.column === c.header);
    const cMajor = colIssues.filter((i) => i.severity === "major").length;
    const cMinor = colIssues.filter((i) => i.severity === "minor").length;
    const status = c.isFullyEmpty ? "Fully Empty" :
                   c.fillRate < 0.5 ? "Sparsely Filled" :
                   c.fillRate < 0.95 ? "Partially Filled" : "Fully Populated";
    const health = c.isFullyEmpty ? 0 :
      Math.max(0, Math.min(100, Math.round(c.fillRate * 60 + (1 - colIssues.length / Math.max(1, r.totalRows)) * 40)));
    colAOA.push([
      c.header, c.type, status,
      `${Math.round(c.fillRate * 100)}%`,
      `${Math.round(c.hyperlinkRate * 100)}%`,
      colIssues.length, cMajor, cMinor, health,
    ]);
  }
  const ws4 = XLSX.utils.aoa_to_sheet(colAOA);
  ws4["!cols"] = [{ wch: 28 }, { wch: 16 }, { wch: 18 }, { wch: 10 }, { wch: 14 }, { wch: 14 }, { wch: 8 }, { wch: 8 }, { wch: 12 }];
  XLSX.utils.book_append_sheet(wb, ws4, "4. Column Insights");

  // ── Sheet 5 (bonus): AI Patterns & Recommendations ──
  if (r.aiSummary || (r.aiRecommendations && r.aiRecommendations.length)) {
    const recAOA = [];
    recAOA.push(["AUDITOR PATTERNS DETECTED"]);
    const patterns = r.aiSummary?.top_patterns || r.aiRecommendations || [];
    if (patterns.length === 0) recAOA.push(["No specific patterns flagged."]);
    else patterns.forEach((p, i) => recAOA.push([`${i + 1}. ${p}`]));
    recAOA.push([]);
    recAOA.push(["RECOMMENDED ACTIONS"]);
    const recs = r.aiSummary?.recommendations || [];
    if (recs.length === 0) recAOA.push(["No additional recommendations."]);
    else recs.forEach((rc, i) => recAOA.push([`${i + 1}. ${rc}`]));
    const ws5 = XLSX.utils.aoa_to_sheet(recAOA);
    ws5["!cols"] = [{ wch: 110 }];
    XLSX.utils.book_append_sheet(wb, ws5, "5. AI Insights");
  }

  return XLSX.write(wb, { bookType: "xlsx", type: "array" });
};

// ═════════════════════════════════════════════════════════════════════════════
// MARKDOWN EXPORT (preserved, updated for new taxonomy)
// ═════════════════════════════════════════════════════════════════════════════

const generateMarkdownReport = (r) => {
  const rating = ratingFromScore(r.scores.overall);
  const major = r.issues.filter((i) => i.severity === "major").length;
  const minor = r.issues.filter((i) => i.severity === "minor").length;
  const lines = [];
  lines.push(`# Quality Audit Report — ${r.projectName}`);
  lines.push("");
  lines.push(`*Generated ${new Date(r.timestamp).toLocaleString()} · Source: ${r.fileName || "—"}*`);
  lines.push("");
  lines.push("## 1. Executive Summary");
  lines.push("");
  lines.push(`- **Total records:** ${r.totalRows}`);
  lines.push(`- **Total errors:** ${r.issues.length}`);
  lines.push(`- **Major:** ${major}`);
  lines.push(`- **Minor:** ${minor}`);
  lines.push(`- **Accuracy:** ${r.scores.accuracy}%`);
  lines.push(`- **Quality Rating:** ${r.scores.overall}/100 (${rating.label})`);
  lines.push("");
  if (r.aiSummary?.summary) {
    lines.push(`> ${r.aiSummary.summary}`);
    lines.push("");
  }
  lines.push("## 2. Error Category Summary");
  lines.push("");
  lines.push("| Error Type | Group | Major | Minor | Total |");
  lines.push("|------------|-------|-------|-------|-------|");
  const grouped = {};
  for (const iss of r.issues) {
    if (!grouped[iss.category]) grouped[iss.category] = { major: 0, minor: 0, total: 0, group: iss.group };
    grouped[iss.category][iss.severity] = (grouped[iss.category][iss.severity] || 0) + 1;
    grouped[iss.category].total += 1;
  }
  for (const [name, v] of Object.entries(grouped).sort((a,b) => b[1].total - a[1].total)) {
    lines.push(`| ${name} | ${v.group||""} | ${v.major||0} | ${v.minor||0} | ${v.total} |`);
  }
  lines.push("");
  lines.push("## 3. Row-Level Errors");
  lines.push("");
  lines.push("| Row | Column | Error Type | Severity | Description | Suggested Fix |");
  lines.push("|-----|--------|------------|----------|-------------|---------------|");
  const rowIssues = r.issues.filter((i) => i.code !== "COLUMN_FULLY_EMPTY");
  for (const iss of rowIssues.slice(0, 250)) {
    const esc = (s) => String(s || "").replace(/\|/g, "\\|").replace(/\n/g, " ");
    lines.push(`| ${iss.row} | ${esc(iss.column)} | ${esc(iss.category)} | ${iss.severity} | ${esc(iss.description)} | ${esc(iss.fix || iss.defaultFix)} |`);
  }
  if (rowIssues.length > 250) lines.push(`*…${rowIssues.length - 250} more issues. Export Excel/JSON for the full list.*`);
  lines.push("");
  lines.push("## 4. Column-Level Insights");
  lines.push("");
  lines.push("| Column | Type | Status | Fill | Issues |");
  lines.push("|--------|------|--------|------|--------|");
  for (const c of r.columnProfiles) {
    const colIssues = r.issues.filter((i) => i.column === c.header).length;
    const status = c.isFullyEmpty ? "**Fully Empty**" : `${Math.round(c.fillRate * 100)}%`;
    lines.push(`| ${c.header} | ${c.type} | ${status} | ${Math.round(c.fillRate * 100)}% | ${colIssues} |`);
  }
  lines.push("");
  lines.push("## 5. Recommendations");
  lines.push("");
  if (r.aiSummary?.top_patterns?.length) {
    lines.push("**Patterns:**");
    r.aiSummary.top_patterns.forEach((p) => lines.push(`- ${p}`));
    lines.push("");
  }
  if (r.aiSummary?.recommendations?.length) {
    r.aiSummary.recommendations.forEach((rec, i) => lines.push(`${i + 1}. ${rec}`));
  }
  lines.push("");
  lines.push("---");
  lines.push(`*Generated by Audit Atelier · QC v2.0*`);
  return lines.join("\n");
};

// ═════════════════════════════════════════════════════════════════════════════
// STORAGE
// ═════════════════════════════════════════════════════════════════════════════
const storage = {
  async setAudit(audit) {
    try {
      // Strip __hyperlinks (heavy) before saving
      const lean = { ...audit };
      await window.storage.set(`audit:${audit.id}`, JSON.stringify(lean));
      const idxRaw = await window.storage.get("audit_index").catch(() => null);
      const idx = idxRaw ? JSON.parse(idxRaw.value) : [];
      const entry = {
        id: audit.id, projectName: audit.projectName, timestamp: audit.timestamp,
        overallScore: audit.scores.overall, totalIssues: audit.issues.length, totalRows: audit.totalRows,
      };
      const filtered = idx.filter((e) => e.id !== audit.id);
      await window.storage.set("audit_index", JSON.stringify([entry, ...filtered].slice(0, 50)));
    } catch (e) { console.warn("Storage save failed:", e); }
  },
  async listAudits() {
    try {
      const r = await window.storage.get("audit_index");
      return r ? JSON.parse(r.value) : [];
    } catch { return []; }
  },
  async getAudit(id) {
    try {
      const r = await window.storage.get(`audit:${id}`);
      return r ? JSON.parse(r.value) : null;
    } catch { return null; }
  },
  async deleteAudit(id) {
    try {
      await window.storage.delete(`audit:${id}`);
      const idxRaw = await window.storage.get("audit_index").catch(() => null);
      const idx = idxRaw ? JSON.parse(idxRaw.value) : [];
      await window.storage.set("audit_index", JSON.stringify(idx.filter((e) => e.id !== id)));
    } catch (e) { console.warn("Delete failed:", e); }
  },
};


// ═════════════════════════════════════════════════════════════════════════════
// REUSABLE UI COMPONENTS
// ═════════════════════════════════════════════════════════════════════════════

const Pill = ({ children, color = theme.ink, soft = theme.paperDark, mono = true }) => (
  <span style={{
    display: "inline-flex", alignItems: "center", gap: 4,
    padding: "3px 9px", borderRadius: 999, fontSize: 11, fontWeight: 600,
    letterSpacing: 0.3, textTransform: "uppercase", color, background: soft,
    fontFamily: mono ? fonts.mono : fonts.body, border: `1px solid ${color}22`,
  }}>{children}</span>
);

const SectionHeader = ({ kicker, title, subtitle, accent }) => (
  <div style={{ marginBottom: 22 }}>
    {kicker && (
      <div style={{
        fontFamily: fonts.mono, fontSize: 11, letterSpacing: 2,
        textTransform: "uppercase", color: accent || theme.teal,
        fontWeight: 600, marginBottom: 6,
      }}>{kicker}</div>
    )}
    <div style={{
      fontFamily: fonts.display, fontSize: 28, fontWeight: 500,
      color: theme.ink, letterSpacing: -0.5, lineHeight: 1.15,
    }}>{title}</div>
    {subtitle && (
      <div style={{ marginTop: 6, fontSize: 14, color: theme.inkMuted, maxWidth: 760 }}>{subtitle}</div>
    )}
  </div>
);

const Card = ({ children, style = {}, padded = true, accent }) => (
  <div style={{
    background: theme.parchment,
    border: `1px solid ${theme.rule}`,
    borderTop: accent ? `3px solid ${accent}` : `1px solid ${theme.rule}`,
    borderRadius: 4,
    padding: padded ? 22 : 0,
    boxShadow: "0 1px 0 rgba(26,31,46,0.04)",
    ...style,
  }}>{children}</div>
);

const Button = ({ children, onClick, variant = "primary", icon: Icon, disabled, style = {} }) => {
  const base = {
    display: "inline-flex", alignItems: "center", gap: 8,
    fontFamily: fonts.body, fontWeight: 600, fontSize: 14,
    padding: "10px 18px", borderRadius: 3, border: "1px solid",
    cursor: disabled ? "not-allowed" : "pointer", opacity: disabled ? 0.5 : 1,
    transition: "all 120ms ease", letterSpacing: 0.2,
  };
  const variants = {
    primary: { background: theme.ink, color: theme.paper, borderColor: theme.ink },
    accent:  { background: theme.teal, color: "#fff", borderColor: theme.teal },
    ghost:   { background: "transparent", color: theme.ink, borderColor: theme.rule },
    danger:  { background: theme.oxblood, color: "#fff", borderColor: theme.oxblood },
    forest:  { background: theme.forest, color: "#fff", borderColor: theme.forest },
  };
  return (
    <button
      onClick={onClick} disabled={disabled}
      style={{ ...base, ...variants[variant], ...style }}
      onMouseEnter={(e) => { if (!disabled) e.currentTarget.style.transform = "translateY(-1px)"; }}
      onMouseLeave={(e) => { e.currentTarget.style.transform = "translateY(0)"; }}
    >
      {Icon && <Icon size={16} />}
      {children}
    </button>
  );
};

const SeverityBadge = ({ severity }) => {
  const s = severity === "major"
    ? { c: theme.oxblood, b: theme.oxbloodSoft, label: "Major" }
    : { c: theme.ochre,   b: theme.ochreSoft,   label: "Minor" };
  return <Pill color={s.c} soft={s.b}>{s.label}</Pill>;
};

const SourcePill = ({ source }) => {
  const map = {
    rule: { Icon: Database, label: "Rule" },
    ai: { Icon: Sparkles, label: "AI" },
    external: { Icon: Globe, label: "Web" },
    heuristic: { Icon: Cpu, label: "Heuristic" },
  };
  const { Icon, label } = map[source] || { Icon: AlertCircle, label: "—" };
  return (
    <span style={{
      display: "inline-flex", alignItems: "center", gap: 4,
      fontSize: 10, fontFamily: fonts.mono, color: theme.inkMuted,
      letterSpacing: 1, textTransform: "uppercase",
    }}>
      <Icon size={10} />{label}
    </span>
  );
};

const Toggle = ({ checked, onChange, label, description, icon: Icon }) => (
  <div onClick={() => onChange(!checked)} style={{
    display: "flex", alignItems: "flex-start", gap: 14, padding: 12,
    border: `1px solid ${checked ? theme.forest : theme.rule}`,
    background: checked ? theme.forestSoft : "transparent",
    borderRadius: 4, cursor: "pointer", transition: "all 150ms ease",
  }}>
    <div style={{
      width: 36, height: 20, borderRadius: 999,
      background: checked ? theme.forest : theme.rule,
      position: "relative", flexShrink: 0, marginTop: 2,
      transition: "background 150ms ease",
    }}>
      <div style={{
        width: 14, height: 14, borderRadius: "50%", background: "#fff",
        position: "absolute", top: 3, left: checked ? 19 : 3,
        transition: "left 150ms ease", boxShadow: "0 1px 2px rgba(0,0,0,0.2)",
      }}/>
    </div>
    <div style={{ flex: 1 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 2 }}>
        {Icon && <Icon size={14} color={checked ? theme.forest : theme.inkMuted} />}
        <div style={{ fontWeight: 600, fontSize: 14 }}>{label}</div>
      </div>
      <div style={{ fontSize: 12, color: theme.inkMuted, lineHeight: 1.5 }}>{description}</div>
    </div>
  </div>
);


// ═════════════════════════════════════════════════════════════════════════════
// MAIN APP
// ═════════════════════════════════════════════════════════════════════════════

export default function QualityAuditTool() {
  const [stage, setStage] = useState("upload");
  const [fileName, setFileName] = useState("");
  const [sheets, setSheets] = useState([]);
  const [introSheetName, setIntroSheetName] = useState(null);
  const [activeDataSheet, setActiveDataSheet] = useState(null);
  const [introMeta, setIntroMeta] = useState({ fields: [], rawText: "", mandatoryFields: [] });
  const [columnProfiles, setColumnProfiles] = useState([]);
  const [dataRows, setDataRows] = useState([]);
  const [headers, setHeaders] = useState([]);
  const [projectName, setProjectName] = useState("Untitled Project");

  const [auditConfig, setAuditConfig] = useState({
    mandatoryFields: [],          // detected from intro
    requiredFields: [],           // user-confirmed
    targetTier: "any",            // "decision_maker" | "any"
    enableAI: true,
    enableExternal: false,
  });

  const [auditProgress, setAuditProgress] = useState({ phase: "", pct: 0, log: [] });
  const [report, setReport] = useState(null);
  const [auditHistory, setAuditHistory] = useState([]);
  const [showHistory, setShowHistory] = useState(false);

  const [activeReportTab, setActiveReportTab] = useState("summary");
  const [errorFilter, setErrorFilter] = useState({ severity: "all", category: "all", search: "" });

  useEffect(() => { storage.listAudits().then(setAuditHistory); }, []);

  const handleFile = async (file) => {
    setFileName(file.name);
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "csv") {
      Papa.parse(file, {
        complete: (result) => {
          const data = result.data;
          const sheet = {
            name: file.name.replace(/\.csv$/i, ""),
            rowCount: data.length,
            colCount: Math.max(0, ...data.map((r) => r.length)),
            introScore: 0, isIntro: false, raw: data, hyperlinks: {},
          };
          setSheets([sheet]);
          setIntroSheetName(null);
          setActiveDataSheet(sheet.name);
          loadDataFromSheet(sheet);
          setProjectName(file.name.replace(/\.csv$/i, ""));
          setStage("review");
        },
        skipEmptyLines: false,
      });
    } else if (ext === "xlsx" || ext === "xls" || ext === "xlsm") {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellHTML: false, cellFormula: false });
      const detected = detectSheetRoles(wb);
      setSheets(detected);
      const intro = detected.find((s) => s.isIntro);
      setIntroSheetName(intro?.name || null);
      const dataSheets = detected.filter((s) => !s.isIntro);
      const firstData = dataSheets[0] || detected[0];
      setActiveDataSheet(firstData.name);
      let parsedIntro = { fields: [], rawText: "", mandatoryFields: [] };
      if (intro) {
        parsedIntro = parseIntroMetadata(intro);
        setIntroMeta(parsedIntro);
      }
      loadDataFromSheet(firstData, parsedIntro);
      setProjectName(file.name.replace(/\.[^.]+$/, ""));
      setStage("review");
    } else {
      alert(`Unsupported file type: .${ext}. Please upload .xlsx, .xls, or .csv`);
    }
  };

  const loadDataFromSheet = (sheet, parsedIntro = null) => {
    const { headers, rows } = parseDataSheet(sheet);
    setHeaders(headers);
    setDataRows(rows);
    const profiles = profileColumns(headers, rows);
    setColumnProfiles(profiles);

    // Auto-suggest required fields ONLY if introMeta has them OR high-fill core types
    const autoMandatory = parsedIntro?.mandatoryFields || introMeta.mandatoryFields || [];
    setAuditConfig((c) => ({
      ...c,
      mandatoryFields: autoMandatory,
      requiredFields: autoMandatory.length > 0
        ? profiles.filter((p) => autoMandatory.some((m) =>
            p.header.toLowerCase().includes(m) || p.type.toLowerCase().includes(m.replace(" ", "_"))
          )).map((p) => p.header)
        : profiles
            .filter((p) => p.fillRate > 0.92 && ["email","company","first_name","last_name","person_name"].includes(p.type))
            .map((p) => p.header),
    }));
  };

  const [dragActive, setDragActive] = useState(false);
  const fileInputRef = useRef(null);
  const onDrop = (e) => {
    e.preventDefault();
    setDragActive(false);
    const file = e.dataTransfer.files?.[0];
    if (file) handleFile(file);
  };

  const runAudit = async () => {
    setStage("running");
    setAuditProgress({ phase: "Initializing", pct: 0, log: ["Starting audit pipeline…"] });
    const log = (msg) => setAuditProgress((p) => ({ ...p, log: [...p.log, msg].slice(-60) }));

    let allIssues = [];
    let aiRecommendations = [];

    // Phase 1: Rule-based QC validation
    setAuditProgress((p) => ({ ...p, phase: "Rule-based QC validation", pct: 0.05 }));
    log(`Running rule-based QC across ${dataRows.length} rows × ${columnProfiles.length} columns…`);
    const ruleIssues = runQCValidation(dataRows, columnProfiles, auditConfig);
    allIssues.push(...ruleIssues);
    const emptyCols = ruleIssues.filter((i) => i.code === "COLUMN_FULLY_EMPTY").length;
    log(`Rule engine found ${ruleIssues.length} issues (${emptyCols} fully-empty columns).`);
    setAuditProgress((p) => ({ ...p, pct: 0.3 }));

    // Phase 2: AI contextual (focused, only if enabled)
    if (auditConfig.enableAI && dataRows.length > 0) {
      setAuditProgress((p) => ({ ...p, phase: "AI semantic checks", pct: 0.32 }));
      log("Engaging AI auditor for semantic-only checks (rule duplicates suppressed)…");
      try {
        const { issues, recommendations } = await runAIContextualValidation({
          rows: dataRows,
          columnProfiles,
          projectContext: introMeta.rawText || projectName,
          onProgress: (p) => setAuditProgress((prog) => ({ ...prog, pct: 0.32 + p * 0.4 })),
        });
        allIssues.push(...issues);
        aiRecommendations = recommendations;
        log(`AI flagged ${issues.length} semantic issues + ${recommendations.length} pattern observations.`);
      } catch (e) {
        log(`AI validation error: ${e.message}`);
      }
    }

    // Phase 3: External (sampled, opt-in)
    if (auditConfig.enableExternal) {
      setAuditProgress((p) => ({ ...p, phase: "External web verification", pct: 0.74 }));
      log("Running external verification on sampled records…");
      try {
        const { issues } = await runExternalValidation({
          rows: dataRows, columnProfiles,
          onProgress: (p) => setAuditProgress((prog) => ({ ...prog, pct: 0.74 + p * 0.2 })),
        });
        allIssues.push(...issues);
        log(`External checks flagged ${issues.length} unverified entries.`);
      } catch (e) {
        log(`External validation error: ${e.message}`);
      }
    }

    setAuditProgress((p) => ({ ...p, phase: "Compiling report", pct: 0.96 }));
    log("Computing scores and generating report…");

    const scores = computeScores(allIssues, dataRows.length, columnProfiles);

    let aiSummary = null;
    if (auditConfig.enableAI) {
      try {
        const top = allIssues.slice(0, 30).map(({ row, column, category, severity, description }) => ({
          row, column, category, severity, description,
        }));
        const summaryText = await callClaude({
          system: `You are an expert Quality Manager writing a concise executive summary for a B2B data audit. Output STRICT JSON:
{"summary":"2-3 sentence narrative referencing the actual error patterns","top_patterns":["pattern 1","pattern 2","pattern 3"],"recommendations":["specific actionable rec 1","specific actionable rec 2","specific actionable rec 3"]}`,
          user: `Project: ${projectName}
Total records: ${dataRows.length}
Total errors: ${allIssues.length} (Major: ${allIssues.filter((i)=>i.severity==="major").length}, Minor: ${allIssues.filter((i)=>i.severity==="minor").length})
Quality scores: ${JSON.stringify(scores)}
Mandatory fields detected: ${auditConfig.mandatoryFields.join(", ") || "(none specified)"}
Sample issues:
${JSON.stringify(top, null, 2)}
${aiRecommendations.length ? `\nAI-observed patterns: ${aiRecommendations.join("; ")}` : ""}`,
          maxTokens: 800,
        });
        aiSummary = safeJSONParse(summaryText);
      } catch (e) {
        log(`Summary generation failed: ${e.message}`);
      }
    }

    // Strip __hyperlinks from rows in saved record (heavy)
    const auditRecord = {
      id: `audit_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
      projectName,
      timestamp: new Date().toISOString(),
      fileName, totalRows: dataRows.length, headers, columnProfiles,
      issues: allIssues, scores, aiSummary, aiRecommendations,
      config: {
        mandatoryFields: auditConfig.mandatoryFields,
        requiredFields: auditConfig.requiredFields,
        targetTier: auditConfig.targetTier,
        enableAI: auditConfig.enableAI,
        enableExternal: auditConfig.enableExternal,
      },
      introMeta: { fields: introMeta.fields, mandatoryFields: introMeta.mandatoryFields },
    };

    setReport(auditRecord);
    await storage.setAudit(auditRecord);
    const updated = await storage.listAudits();
    setAuditHistory(updated);

    setAuditProgress((p) => ({ ...p, phase: "Complete", pct: 1 }));
    log("Audit complete.");
    setTimeout(() => setStage("report"), 400);
  };

  const exportReport = (format = "xlsx") => {
    if (!report) return;
    const safeName = report.projectName.replace(/\s+/g, "_");
    if (format === "xlsx") {
      const buf = generateExcelReport(report);
      const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `${safeName}_QC_Report.xlsx`; a.click();
      URL.revokeObjectURL(url);
    } else if (format === "json") {
      const blob = new Blob([JSON.stringify(report, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `${safeName}_QC_Report.json`; a.click();
      URL.revokeObjectURL(url);
    } else {
      const blob = new Blob([generateMarkdownReport(report)], { type: "text/markdown" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `${safeName}_QC_Report.md`; a.click();
      URL.revokeObjectURL(url);
    }
  };

  const resetAll = () => {
    setStage("upload"); setFileName(""); setSheets([]);
    setIntroSheetName(null); setActiveDataSheet(null);
    setIntroMeta({ fields: [], rawText: "", mandatoryFields: [] });
    setColumnProfiles([]); setDataRows([]); setHeaders([]);
    setProjectName("Untitled Project"); setReport(null);
    setAuditConfig({
      mandatoryFields: [], requiredFields: [], targetTier: "any",
      enableAI: true, enableExternal: false,
    });
  };

  return (
    <div style={{
      minHeight: "100vh", background: theme.paper,
      fontFamily: fonts.body, color: theme.ink, display: "flex",
    }}>
      <FontInjector />
      <Sidebar
        stage={stage} history={auditHistory}
        showHistory={showHistory} setShowHistory={setShowHistory}
        onLoadAudit={async (id) => {
          const a = await storage.getAudit(id);
          if (a) {
            setReport(a); setProjectName(a.projectName);
            setHeaders(a.headers); setColumnProfiles(a.columnProfiles);
            setIntroMeta({ fields: a.introMeta?.fields || [], rawText: "", mandatoryFields: a.introMeta?.mandatoryFields || [] });
            setStage("report");
          }
        }}
        onDeleteAudit={async (id) => {
          await storage.deleteAudit(id);
          setAuditHistory(await storage.listAudits());
        }}
        onNew={resetAll}
      />
      <main style={{ flex: 1, padding: "32px 44px", maxWidth: 1440, width: "100%" }}>
        {stage === "upload" && (
          <UploadView
            dragActive={dragActive} setDragActive={setDragActive}
            onDrop={onDrop} fileInputRef={fileInputRef} handleFile={handleFile}
          />
        )}
        {stage === "review" && (
          <ReviewView
            fileName={fileName} sheets={sheets}
            introSheetName={introSheetName}
            setIntroSheetName={(n) => {
              setIntroSheetName(n);
              const intro = sheets.find((s) => s.name === n);
              if (intro) {
                const parsed = parseIntroMetadata(intro);
                setIntroMeta(parsed);
                setAuditConfig((c) => ({ ...c, mandatoryFields: parsed.mandatoryFields }));
              } else {
                setIntroMeta({ fields: [], rawText: "", mandatoryFields: [] });
                setAuditConfig((c) => ({ ...c, mandatoryFields: [] }));
              }
            }}
            activeDataSheet={activeDataSheet}
            setActiveDataSheet={(n) => {
              setActiveDataSheet(n);
              const sheet = sheets.find((s) => s.name === n);
              if (sheet) loadDataFromSheet(sheet, introMeta);
            }}
            introMeta={introMeta} headers={headers} dataRows={dataRows}
            columnProfiles={columnProfiles} projectName={projectName}
            setProjectName={setProjectName}
            onContinue={() => setStage("configure")} onBack={resetAll}
          />
        )}
        {stage === "configure" && (
          <ConfigureView
            headers={headers} columnProfiles={columnProfiles}
            auditConfig={auditConfig} setAuditConfig={setAuditConfig}
            introMeta={introMeta}
            onBack={() => setStage("review")} onRun={runAudit}
          />
        )}
        {stage === "running" && <RunningView progress={auditProgress} />}
        {stage === "report" && report && (
          <ReportView
            report={report} activeTab={activeReportTab} setActiveTab={setActiveReportTab}
            errorFilter={errorFilter} setErrorFilter={setErrorFilter}
            onExport={exportReport} onNew={resetAll}
          />
        )}
      </main>
    </div>
  );
}


// ═════════════════════════════════════════════════════════════════════════════
// SIDEBAR
// ═════════════════════════════════════════════════════════════════════════════

const Sidebar = ({ stage, history, showHistory, setShowHistory, onLoadAudit, onDeleteAudit, onNew }) => {
  const stages = [
    { key: "upload", label: "Ingest", icon: Upload },
    { key: "review", label: "Review", icon: Eye },
    { key: "configure", label: "Configure", icon: Settings },
    { key: "running", label: "Audit", icon: Cpu },
    { key: "report", label: "Report", icon: FileCheck },
  ];
  const activeIdx = stages.findIndex((s) => s.key === stage);

  return (
    <aside style={{
      width: 260, background: theme.ink, color: theme.paper,
      padding: "28px 22px", display: "flex", flexDirection: "column",
      gap: 28, position: "sticky", top: 0, height: "100vh", overflowY: "auto",
    }}>
      <div>
        <div style={{
          fontFamily: fonts.mono, fontSize: 10, letterSpacing: 3,
          textTransform: "uppercase", color: theme.tealSoft, opacity: 0.7,
        }}>A Quality Tool · QC v2</div>
        <div style={{
          fontFamily: fonts.display, fontSize: 26, fontWeight: 500,
          letterSpacing: -0.5, lineHeight: 1.05, marginTop: 4,
        }}>
          Audit<span style={{ fontStyle: "italic", color: theme.tealSoft }}>.</span>
          <br />Atelier
        </div>
        <div style={{
          fontSize: 12, color: theme.paperDark, opacity: 0.6,
          marginTop: 8, lineHeight: 1.5,
        }}>QC-grade data auditor · 21 Major + 9 Minor error types</div>
      </div>

      <div>
        <div style={{
          fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2,
          textTransform: "uppercase", color: theme.paperDark,
          opacity: 0.5, marginBottom: 12,
        }}>── Workflow</div>
        <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
          {stages.map((s, i) => {
            const Icon = s.icon;
            const active = i === activeIdx;
            const done = i < activeIdx;
            return (
              <div key={s.key} style={{
                display: "flex", alignItems: "center", gap: 10,
                padding: "8px 10px", borderRadius: 3,
                background: active ? "rgba(205, 224, 223, 0.1)" : "transparent",
                borderLeft: `2px solid ${active ? theme.tealSoft : "transparent"}`,
                fontSize: 13, color: active ? theme.paper : theme.paperDark,
                opacity: done ? 0.5 : 1, fontWeight: active ? 600 : 400,
              }}>
                <Icon size={14} />{s.label}
              </div>
            );
          })}
        </div>
      </div>

      <div>
        <button onClick={() => setShowHistory(!showHistory)} style={{
          background: "transparent", border: "none", color: theme.paperDark,
          fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2,
          textTransform: "uppercase", opacity: 0.7, cursor: "pointer",
          padding: 0, marginBottom: 12, display: "flex", alignItems: "center", gap: 6,
        }}>
          {showHistory ? <ChevronDown size={12} /> : <ChevronRight size={12} />}
          History ({history.length})
        </button>
        {showHistory && (
          <div style={{ display: "flex", flexDirection: "column", gap: 4, maxHeight: 320, overflowY: "auto" }}>
            {history.length === 0 && (
              <div style={{ fontSize: 12, color: theme.paperDark, opacity: 0.4 }}>No prior audits yet.</div>
            )}
            {history.map((h) => (
              <div key={h.id} style={{
                padding: "8px 10px",
                background: "rgba(245, 241, 234, 0.04)",
                border: "1px solid rgba(245, 241, 234, 0.08)",
                borderRadius: 3, fontSize: 12,
              }}>
                <button onClick={() => onLoadAudit(h.id)} style={{
                  background: "transparent", border: "none", color: theme.paper,
                  cursor: "pointer", padding: 0, textAlign: "left",
                  width: "100%", fontWeight: 500, fontFamily: fonts.body,
                }}>{h.projectName}</button>
                <div style={{
                  fontSize: 10, color: theme.paperDark, opacity: 0.6, marginTop: 4,
                  fontFamily: fonts.mono, display: "flex",
                  justifyContent: "space-between", alignItems: "center",
                }}>
                  <span>{new Date(h.timestamp).toLocaleDateString()} · {h.totalRows}r · {h.totalIssues}i · {h.overallScore}/100</span>
                  <button onClick={() => {
                    if (confirm(`Delete audit "${h.projectName}"?`)) onDeleteAudit(h.id);
                  }} style={{
                    background: "transparent", border: "none",
                    color: theme.paperDark, cursor: "pointer", padding: 0, opacity: 0.4,
                  }}><Trash2 size={11} /></button>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>

      <div style={{ marginTop: "auto", display: "flex", flexDirection: "column", gap: 8 }}>
        <button onClick={onNew} style={{
          background: "rgba(205, 224, 223, 0.08)", color: theme.paper,
          border: `1px solid ${theme.tealSoft}40`, fontFamily: fonts.body,
          fontSize: 13, fontWeight: 500, padding: "10px 14px",
          borderRadius: 3, cursor: "pointer", display: "flex",
          alignItems: "center", gap: 8, justifyContent: "center",
        }}><Plus size={14} /> New Audit</button>
        <div style={{
          fontSize: 10, color: theme.paperDark, opacity: 0.4,
          fontFamily: fonts.mono, textAlign: "center", letterSpacing: 1,
        }}>v2.0 · QC-aligned · runs locally</div>
      </div>
    </aside>
  );
};

// ═════════════════════════════════════════════════════════════════════════════
// UPLOAD VIEW
// ═════════════════════════════════════════════════════════════════════════════

const UploadView = ({ dragActive, setDragActive, onDrop, fileInputRef, handleFile }) => (
  <div style={{ paddingTop: 60, maxWidth: 880 }}>
    <SectionHeader
      kicker="01 — Ingest"
      title="Bring your dataset in for examination."
      subtitle="Upload an Excel workbook or CSV. The auditor will identify your project's intro/instructions tab, detect mandatory fields, and surface the working dataset for review."
    />

    <div
      onDragOver={(e) => { e.preventDefault(); setDragActive(true); }}
      onDragLeave={() => setDragActive(false)}
      onDrop={onDrop}
      onClick={() => fileInputRef.current?.click()}
      style={{
        marginTop: 24, padding: "60px 40px",
        border: `2px dashed ${dragActive ? theme.teal : theme.rule}`,
        borderRadius: 4, background: dragActive ? theme.tealSoft : theme.parchment,
        textAlign: "center", cursor: "pointer", transition: "all 200ms ease",
      }}
    >
      <div style={{
        width: 64, height: 64, background: theme.ink, color: theme.paper,
        borderRadius: "50%", display: "inline-flex", alignItems: "center",
        justifyContent: "center", marginBottom: 18,
      }}><Upload size={26} strokeWidth={1.5} /></div>
      <div style={{ fontFamily: fonts.display, fontSize: 22, fontWeight: 500, marginBottom: 6 }}>
        Drop your file here
      </div>
      <div style={{ fontSize: 13, color: theme.inkMuted, marginBottom: 18 }}>
        or click to browse · supports{" "}
        <code style={{ fontFamily: fonts.mono, background: theme.paperDark, padding: "1px 6px", borderRadius: 2 }}>.xlsx</code>
        {" · "}
        <code style={{ fontFamily: fonts.mono, background: theme.paperDark, padding: "1px 6px", borderRadius: 2 }}>.xls</code>
        {" · "}
        <code style={{ fontFamily: fonts.mono, background: theme.paperDark, padding: "1px 6px", borderRadius: 2 }}>.csv</code>
      </div>
      <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.xlsm,.csv"
        onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
        style={{ display: "none" }}/>
    </div>

    <div style={{ marginTop: 50, display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 20 }}>
      {[
        { icon: ListChecks, title: "21 Major + 9 Minor types", body: "Detects every error type in your QC framework — Wrong Email, Domain Mismatch, Wrong Contact, Copy-Paste, and more." },
        { icon: Link2, title: "Hyperlink-aware", body: "Excel cells with embedded hyperlinks are correctly recognized — Source URLs and links are no longer flagged as formatting errors." },
        { icon: Briefcase, title: "B2B intelligence", body: "Global decision-maker title classification, industry normalization, name/email coherence, domain/company consistency." },
      ].map((f, i) => {
        const Icon = f.icon;
        return (
          <Card key={i} accent={theme.teal}>
            <Icon size={20} color={theme.teal} strokeWidth={1.5} />
            <div style={{ fontFamily: fonts.display, fontSize: 17, fontWeight: 500, marginTop: 10, marginBottom: 4 }}>
              {f.title}
            </div>
            <div style={{ fontSize: 13, color: theme.inkMuted, lineHeight: 1.55 }}>{f.body}</div>
          </Card>
        );
      })}
    </div>
  </div>
);

// ═════════════════════════════════════════════════════════════════════════════
// REVIEW VIEW
// ═════════════════════════════════════════════════════════════════════════════

const ReviewView = ({
  fileName, sheets, introSheetName, setIntroSheetName,
  activeDataSheet, setActiveDataSheet, introMeta, headers, dataRows,
  columnProfiles, projectName, setProjectName, onContinue, onBack,
}) => {
  const emptyCount = columnProfiles.filter((c) => c.isFullyEmpty).length;
  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-end" }}>
        <SectionHeader
          kicker="02 — Review"
          title="Confirm what we found."
          subtitle={`Parsed from ${fileName}. ${introMeta.mandatoryFields.length > 0 ? `Detected ${introMeta.mandatoryFields.length} mandatory fields from the intro tab. ` : ""}Verify before configuring.`}
        />
        <div style={{ display: "flex", gap: 8 }}>
          <Button variant="ghost" icon={ArrowLeft} onClick={onBack}>Back</Button>
          <Button variant="primary" icon={ArrowRight} onClick={onContinue}>Configure Audit</Button>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 2fr", gap: 22, marginTop: 24 }}>
        <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
          <Card accent={theme.teal}>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.teal, marginBottom: 8 }}>Project</div>
            <input value={projectName} onChange={(e) => setProjectName(e.target.value)}
              style={{
                width: "100%", fontFamily: fonts.display, fontSize: 22, fontWeight: 500,
                border: "none", background: "transparent", color: theme.ink,
                outline: "none", padding: 0, marginBottom: 4,
              }}/>
            <div style={{ fontSize: 12, color: theme.inkMuted, fontFamily: fonts.mono }}>{fileName}</div>
          </Card>

          <Card>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 12 }}>
              Sheets Detected ({sheets.length})
            </div>
            {sheets.map((s) => (
              <div key={s.name} style={{
                padding: "10px 12px", marginBottom: 6,
                background: s.name === activeDataSheet ? theme.tealSoft : s.name === introSheetName ? theme.ochreSoft : theme.paperDark,
                border: `1px solid ${s.name === activeDataSheet ? theme.teal : s.name === introSheetName ? theme.ochre : theme.rule}`,
                borderRadius: 3, fontSize: 13,
              }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }}>
                  <div style={{ fontWeight: 600, fontFamily: fonts.mono, fontSize: 12 }}>
                    <FileSpreadsheet size={12} style={{ marginRight: 6, verticalAlign: "middle" }} />{s.name}
                  </div>
                  <div style={{ display: "flex", gap: 4 }}>
                    <button onClick={() => setIntroSheetName(s.name === introSheetName ? null : s.name)} style={{
                      fontSize: 10, fontFamily: fonts.mono, letterSpacing: 0.5,
                      textTransform: "uppercase", padding: "3px 7px", borderRadius: 2,
                      border: `1px solid ${s.name === introSheetName ? theme.ochre : theme.rule}`,
                      background: s.name === introSheetName ? theme.ochre : "transparent",
                      color: s.name === introSheetName ? "#fff" : theme.inkMuted,
                      cursor: "pointer", fontWeight: 600,
                    }}>Intro</button>
                    <button onClick={() => setActiveDataSheet(s.name)} style={{
                      fontSize: 10, fontFamily: fonts.mono, letterSpacing: 0.5,
                      textTransform: "uppercase", padding: "3px 7px", borderRadius: 2,
                      border: `1px solid ${s.name === activeDataSheet ? theme.teal : theme.rule}`,
                      background: s.name === activeDataSheet ? theme.teal : "transparent",
                      color: s.name === activeDataSheet ? "#fff" : theme.inkMuted,
                      cursor: "pointer", fontWeight: 600,
                    }}>Data</button>
                  </div>
                </div>
                <div style={{ fontSize: 11, color: theme.inkMuted, marginTop: 4, fontFamily: fonts.mono }}>
                  {s.rowCount} rows · {s.colCount} cols
                </div>
              </div>
            ))}
          </Card>

          {introSheetName && introMeta.fields.length > 0 && (
            <Card accent={theme.ochre}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.ochre }}>
                  Project Brief
                </div>
                {introMeta.mandatoryFields.length > 0 && (
                  <Pill color={theme.oxblood} soft={theme.oxbloodSoft}>
                    {introMeta.mandatoryFields.length} mandatory
                  </Pill>
                )}
              </div>
              {introMeta.mandatoryFields.length > 0 && (
                <div style={{ marginBottom: 12, padding: "8px 10px", background: theme.oxbloodSoft, borderRadius: 3, fontSize: 12 }}>
                  <strong>Detected mandatory:</strong> {introMeta.mandatoryFields.join(", ")}
                </div>
              )}
              <div style={{ maxHeight: 320, overflowY: "auto" }}>
                {introMeta.fields.map((f, i) => (
                  <div key={i} style={{ padding: "6px 0", borderBottom: i < introMeta.fields.length - 1 ? `1px solid ${theme.ruleSoft}` : "none" }}>
                    <div style={{ fontSize: 10, fontFamily: fonts.mono, letterSpacing: 1, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 2 }}>{f.key}</div>
                    <div style={{ fontSize: 13, color: theme.ink, lineHeight: 1.5 }}>{f.value}</div>
                  </div>
                ))}
              </div>
            </Card>
          )}
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
          <Card>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
              <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted }}>
                Column Profile · {activeDataSheet}
              </div>
              {emptyCount > 0 && (
                <Pill color={theme.oxblood} soft={theme.oxbloodSoft}>{emptyCount} fully empty</Pill>
              )}
            </div>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
              {columnProfiles.map((c) => (
                <div key={c.header} style={{
                  padding: "8px 10px",
                  background: c.isFullyEmpty ? theme.oxbloodSoft : theme.paperDark,
                  border: `1px solid ${c.isFullyEmpty ? theme.oxblood : theme.rule}`,
                  borderRadius: 3, fontSize: 12, display: "flex",
                  flexDirection: "column", gap: 4, minWidth: 140,
                }}>
                  <div style={{ fontWeight: 600, fontFamily: fonts.body, fontSize: 13 }}>{c.header}</div>
                  <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
                    <Pill color={theme.teal} soft={theme.tealSoft}>{c.type}</Pill>
                    {c.isFullyEmpty ? (
                      <Pill color={theme.oxblood} soft={theme.oxbloodSoft}>Empty</Pill>
                    ) : (
                      <span style={{ fontFamily: fonts.mono, fontSize: 10, color: theme.inkMuted }}>
                        {Math.round(c.fillRate * 100)}% filled
                      </span>
                    )}
                    {c.hyperlinkRate > 0.1 && (
                      <span style={{ fontFamily: fonts.mono, fontSize: 10, color: theme.teal }}>
                        🔗 {Math.round(c.hyperlinkRate * 100)}%
                      </span>
                    )}
                  </div>
                </div>
              ))}
            </div>
          </Card>

          <Card padded={false}>
            <div style={{ padding: "16px 22px 12px", borderBottom: `1px solid ${theme.rule}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted }}>
                Data Preview · {dataRows.length} rows total
              </div>
              <div style={{ fontFamily: fonts.mono, fontSize: 10, color: theme.inkMuted }}>showing first 8</div>
            </div>
            <div style={{ overflowX: "auto", maxHeight: 380 }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead>
                  <tr style={{ background: theme.paperDark, position: "sticky", top: 0 }}>
                    <th style={{ padding: "8px 10px", textAlign: "left", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1, textTransform: "uppercase", color: theme.inkMuted, borderRight: `1px solid ${theme.rule}` }}>#</th>
                    {headers.map((h) => (
                      <th key={h} style={{ padding: "8px 10px", textAlign: "left", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1, textTransform: "uppercase", color: theme.inkMuted, borderRight: `1px solid ${theme.rule}`, whiteSpace: "nowrap" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {dataRows.slice(0, 8).map((r, i) => (
                    <tr key={i} style={{ borderTop: `1px solid ${theme.ruleSoft}` }}>
                      <td style={{ padding: "8px 10px", fontFamily: fonts.mono, fontSize: 11, color: theme.inkMuted }}>{r.__row}</td>
                      {headers.map((h) => {
                        const link = r.__hyperlinks?.[h];
                        return (
                          <td key={h} style={{ padding: "8px 10px", maxWidth: 200, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                            {link ? (
                              <span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}>
                                <Link2 size={10} color={theme.teal} />
                                {String(r[h] ?? "") || link.slice(0, 30)}
                              </span>
                            ) : String(r[h] ?? "")}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </Card>
        </div>
      </div>
    </div>
  );
};


// ═════════════════════════════════════════════════════════════════════════════
// CONFIGURE VIEW
// ═════════════════════════════════════════════════════════════════════════════

const ConfigureView = ({ headers, columnProfiles, auditConfig, setAuditConfig, introMeta, onBack, onRun }) => {
  const detectedMandatory = auditConfig.mandatoryFields || [];

  const toggleRequired = (h) => {
    setAuditConfig((c) => ({
      ...c,
      requiredFields: c.requiredFields.includes(h)
        ? c.requiredFields.filter((x) => x !== h)
        : [...c.requiredFields, h],
    }));
  };

  const tierOptions = [
    { value: "any", label: "Any role", desc: "Audit will not penalize entry-level or non-DM titles" },
    { value: "decision_maker", label: "Decision-makers only", desc: "Flag entry-level or junior IC titles as Wrong Person" },
  ];

  return (
    <div style={{ maxWidth: 1100, margin: "0 auto", padding: "40px 56px 80px" }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 28 }}>
        <div>
          <SectionHeader
            kicker="Stage 03 · Configure"
            title="Calibrate the audit"
            subtitle="Confirm what counts as mandatory, target seniority, and which engines to run."
          />
        </div>
        <div style={{ display: "flex", gap: 10 }}>
          <Button variant="ghost" icon={ArrowLeft} onClick={onBack}>Back</Button>
          <Button variant="forest" icon={Play} onClick={onRun}>Run audit</Button>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 22, marginBottom: 22 }}>

        {/* Mandatory fields card */}
        <Card>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
            <div>
              <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Mandatory fields</div>
              <div style={{ fontFamily: fonts.display, fontSize: 22, fontWeight: 600, color: theme.ink }}>What must be filled</div>
            </div>
            <Pill color={theme.oxblood} soft={theme.oxbloodSoft}>Major if missing</Pill>
          </div>
          <p style={{ fontSize: 13, color: theme.inkMuted, lineHeight: 1.6, margin: "0 0 14px" }}>
            Empty values in these columns will be flagged as <strong style={{ color: theme.oxblood }}>Major</strong> errors.
            Other columns get <em>Minor</em> severity for missing data.
            {detectedMandatory.length > 0 && " Pre-selected from the project brief."}
          </p>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {headers.map((h) => {
              const active = auditConfig.requiredFields.includes(h);
              const wasDetected = detectedMandatory.includes(h);
              return (
                <button
                  key={h}
                  onClick={() => toggleRequired(h)}
                  style={{
                    padding: "8px 14px",
                    borderRadius: 999,
                    border: `1.5px solid ${active ? theme.oxblood : theme.rule}`,
                    background: active ? theme.oxblood : (wasDetected ? theme.oxbloodSoft : "transparent"),
                    color: active ? theme.parchment : theme.ink,
                    fontFamily: fonts.body, fontSize: 12, fontWeight: 500,
                    cursor: "pointer", transition: "all 0.15s",
                    display: "inline-flex", alignItems: "center", gap: 6,
                  }}
                >
                  {wasDetected && !active && <span style={{ fontSize: 9, opacity: 0.7 }}>★</span>}
                  {h}
                </button>
              );
            })}
          </div>
          {auditConfig.requiredFields.length === 0 && (
            <div style={{ marginTop: 14, padding: "10px 14px", background: theme.parchment, border: `1px solid ${theme.rule}`, borderRadius: 4, fontSize: 12, color: theme.inkMuted }}>
              <Info size={11} style={{ display: "inline", marginRight: 6, verticalAlign: -1 }} />
              No mandatory fields selected — the audit will treat all missing data as Minor.
            </div>
          )}
        </Card>

        {/* Target tier card */}
        <Card>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
            <div>
              <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Target seniority</div>
              <div style={{ fontFamily: fonts.display, fontSize: 22, fontWeight: 600, color: theme.ink }}>Who should the leads be?</div>
            </div>
            <Briefcase size={20} color={theme.teal} />
          </div>
          <p style={{ fontSize: 13, color: theme.inkMuted, lineHeight: 1.6, margin: "0 0 14px" }}>
            Choose whether the QC engine should validate that contacts hold decision-making titles.
          </p>
          <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            {tierOptions.map((opt) => {
              const active = auditConfig.targetTier === opt.value;
              return (
                <button
                  key={opt.value}
                  onClick={() => setAuditConfig((c) => ({ ...c, targetTier: opt.value }))}
                  style={{
                    textAlign: "left",
                    padding: "14px 18px",
                    borderRadius: 6,
                    border: `1.5px solid ${active ? theme.teal : theme.rule}`,
                    background: active ? theme.tealSoft : "transparent",
                    cursor: "pointer", transition: "all 0.15s",
                  }}
                >
                  <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 4 }}>
                    <div style={{ fontFamily: fonts.body, fontSize: 14, fontWeight: 600, color: active ? theme.teal : theme.ink }}>{opt.label}</div>
                    {active && <CheckCircle size={14} color={theme.teal} />}
                  </div>
                  <div style={{ fontSize: 12, color: theme.inkMuted, lineHeight: 1.5 }}>{opt.desc}</div>
                </button>
              );
            })}
          </div>
        </Card>
      </div>

      {/* Engine toggles */}
      <Card>
        <div style={{ marginBottom: 18 }}>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Validation engines</div>
          <div style={{ fontFamily: fonts.display, fontSize: 22, fontWeight: 600, color: theme.ink }}>Pipeline</div>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 16 }}>
          {/* Always-on rules */}
          <div style={{ padding: "16px 18px", border: `1px solid ${theme.rule}`, borderRadius: 6, background: theme.forestSoft, opacity: 0.9 }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
              <Shield size={16} color={theme.forest} />
              <Pill color={theme.forest} soft="transparent">Always on</Pill>
            </div>
            <div style={{ fontFamily: fonts.body, fontSize: 14, fontWeight: 600, color: theme.forest, marginBottom: 4 }}>Rule engine</div>
            <div style={{ fontSize: 11, color: theme.inkMuted, lineHeight: 1.5 }}>
              30 QC error types. Hyperlink-aware. Format, identity, B2B intelligence, copy-paste detection.
            </div>
          </div>

          <Toggle
            checked={auditConfig.enableAI}
            onChange={(v) => setAuditConfig((c) => ({ ...c, enableAI: v }))}
            icon={Sparkles}
            label="AI semantic checks"
            description="Claude flags name↔email mismatches, fake data, company↔industry coherence. Skips anything rules already catch."
          />

          <Toggle
            checked={auditConfig.enableExternal}
            onChange={(v) => setAuditConfig((c) => ({ ...c, enableExternal: v }))}
            icon={Globe}
            label="External web verification"
            description="Sample-based check (8 companies) using web search. Slower, but catches Wrong Company / dead websites."
          />
        </div>

        <div style={{ marginTop: 18, padding: "12px 16px", background: theme.parchment, border: `1px solid ${theme.rule}`, borderRadius: 4, fontSize: 12, color: theme.inkMuted, lineHeight: 1.6 }}>
          <Info size={12} style={{ display: "inline", marginRight: 6, verticalAlign: -2 }} />
          Rules first, AI second, web third — this layering minimizes API calls and keeps the audit fast.
        </div>
      </Card>

      {/* Summary strip */}
      <div style={{ marginTop: 22, padding: "18px 22px", border: `1px dashed ${theme.rule}`, borderRadius: 4, background: theme.paperDark, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div style={{ display: "flex", gap: 28 }}>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>Mandatory</div>
            <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600 }}>{auditConfig.requiredFields.length} <span style={{ fontSize: 11, color: theme.inkMuted, fontFamily: fonts.body, fontWeight: 400 }}>field{auditConfig.requiredFields.length === 1 ? "" : "s"}</span></div>
          </div>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>Target</div>
            <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600 }}>{auditConfig.targetTier === "decision_maker" ? "DMs only" : "Any role"}</div>
          </div>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>Engines</div>
            <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600 }}>
              {1 + (auditConfig.enableAI ? 1 : 0) + (auditConfig.enableExternal ? 1 : 0)} <span style={{ fontSize: 11, color: theme.inkMuted, fontFamily: fonts.body, fontWeight: 400 }}>active</span>
            </div>
          </div>
        </div>
        <Button variant="forest" icon={Play} onClick={onRun}>Run audit</Button>
      </div>
    </div>
  );
};


// ═════════════════════════════════════════════════════════════════════════════
// RUNNING VIEW
// ═════════════════════════════════════════════════════════════════════════════

const RunningView = ({ progress }) => (
  <div style={{ maxWidth: 900, margin: "0 auto", padding: "60px 56px", display: "flex", flexDirection: "column", alignItems: "center" }}>
    <div style={{ width: "100%", textAlign: "center", marginBottom: 36 }}>
      <Loader2 size={36} color={theme.teal} style={{ animation: "spin 1.6s linear infinite", margin: "0 auto 18px" }} />
      <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 3, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 10 }}>
        Stage 04 · Running
      </div>
      <h2 style={{ fontFamily: fonts.display, fontSize: 38, fontWeight: 500, color: theme.ink, margin: "0 0 8px", letterSpacing: -0.5 }}>
        {progress.phase || "Initializing audit…"}
      </h2>
      <div style={{ fontSize: 14, color: theme.inkMuted }}>
        {Math.round((progress.pct || 0) * 100)}% complete
      </div>
    </div>

    <div style={{ width: "100%", height: 6, background: theme.paperDark, borderRadius: 3, overflow: "hidden", marginBottom: 28 }}>
      <div style={{
        width: `${(progress.pct || 0) * 100}%`,
        height: "100%",
        background: `linear-gradient(90deg, ${theme.teal}, ${theme.forest})`,
        transition: "width 0.4s ease",
      }} />
    </div>

    <Card padded={false} style={{ width: "100%" }}>
      <div style={{ padding: "12px 22px", borderBottom: `1px solid ${theme.rule}`, fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted }}>
        Audit log
      </div>
      <div style={{ padding: "16px 22px", maxHeight: 320, overflowY: "auto", fontFamily: fonts.mono, fontSize: 12, lineHeight: 1.8 }}>
        {(progress.log || []).map((line, i) => (
          <div key={i} style={{ color: i === (progress.log.length - 1) ? theme.ink : theme.inkMuted }}>
            <span style={{ color: theme.inkMuted, marginRight: 8 }}>›</span>{line}
          </div>
        ))}
        {(progress.log || []).length === 0 && (
          <div style={{ color: theme.inkMuted, fontStyle: "italic" }}>Waiting for first event…</div>
        )}
      </div>
    </Card>

    <style>{`@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }`}</style>
  </div>
);


// ═════════════════════════════════════════════════════════════════════════════
// REPORT VIEW — 6 tabs
// ═════════════════════════════════════════════════════════════════════════════

const REPORT_TABS = [
  { key: "summary",  label: "Executive Summary",   icon: Award },
  { key: "categories", label: "Error Categories", icon: Layers },
  { key: "errors",   label: "Row-Level Errors",   icon: ListChecks },
  { key: "columns",  label: "Column Insights",    icon: ColumnsIcon },
  { key: "ai",       label: "AI Recommendations", icon: Sparkles },
  { key: "scorecard",label: "Quality Scorecard",  icon: Activity },
];

const ReportView = ({ report, activeTab, setActiveTab, errorFilter, setErrorFilter, onExport, onNew }) => {
  return (
    <div style={{ padding: "40px 56px 80px", maxWidth: 1400, margin: "0 auto" }}>
      {/* Header */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 26 }}>
        <div>
          <SectionHeader
            kicker="Stage 05 · Report"
            title={report.projectName}
            subtitle={`Audited ${new Date(report.timestamp).toLocaleString()} · ${report.totalRows} records · ${report.issues.length} issues`}
          />
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", justifyContent: "flex-end" }}>
          <Button variant="forest" icon={Download} onClick={() => onExport("xlsx")}>Excel report</Button>
          <Button variant="ghost" icon={FileText} onClick={() => onExport("md")}>Markdown</Button>
          <Button variant="ghost" icon={Database} onClick={() => onExport("json")}>JSON</Button>
          <Button variant="primary" icon={Plus} onClick={onNew}>New audit</Button>
        </div>
      </div>

      {/* Tabs */}
      <div style={{ display: "flex", gap: 2, borderBottom: `1px solid ${theme.rule}`, marginBottom: 28, overflowX: "auto" }}>
        {REPORT_TABS.map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.key;
          return (
            <button
              key={tab.key}
              onClick={() => setActiveTab(tab.key)}
              style={{
                padding: "12px 18px",
                background: "transparent",
                border: "none",
                borderBottom: `2px solid ${active ? theme.ink : "transparent"}`,
                color: active ? theme.ink : theme.inkMuted,
                fontFamily: fonts.body,
                fontSize: 13,
                fontWeight: active ? 600 : 500,
                cursor: "pointer",
                display: "flex",
                alignItems: "center",
                gap: 8,
                whiteSpace: "nowrap",
                transition: "all 0.15s",
              }}
            >
              <Icon size={14} /> {tab.label}
            </button>
          );
        })}
      </div>

      {activeTab === "summary"   && <SummaryTab report={report} />}
      {activeTab === "categories"&& <CategoriesTab report={report} />}
      {activeTab === "errors"    && <ErrorsTab report={report} errorFilter={errorFilter} setErrorFilter={setErrorFilter} />}
      {activeTab === "columns"   && <ColumnInsightsTab report={report} />}
      {activeTab === "ai"        && <RecommendationsTab report={report} />}
      {activeTab === "scorecard" && <ScorecardTab report={report} />}
    </div>
  );
};


// ─── SUMMARY TAB ────────────────────────────────────────────────────────────
const SummaryTab = ({ report }) => {
  const { scores, issues, totalRows } = report;
  const rating = ratingFromScore(scores.overall);
  const major = issues.filter((i) => i.severity === "major").length;
  const minor = issues.filter((i) => i.severity === "minor").length;
  const accuracyPct = scores.accuracy;

  const heroStats = [
    { label: "Total records", value: totalRows.toLocaleString(), color: theme.ink },
    { label: "Major errors", value: major.toLocaleString(), color: theme.oxblood },
    { label: "Minor errors", value: minor.toLocaleString(), color: theme.ochre },
    { label: "Accuracy", value: `${accuracyPct}%`, color: theme.forest },
  ];

  const scoreRows = [
    { label: "Accuracy",     value: scores.accuracy,     color: theme.forest, weight: "40%" },
    { label: "Completeness", value: scores.completeness, color: theme.teal,   weight: "25%" },
    { label: "Consistency",  value: scores.consistency,  color: theme.ochre,  weight: "15%" },
    { label: "Reliability",  value: scores.reliability,  color: theme.plum,   weight: "20%" },
  ];

  const topCritical = issues.filter((i) => i.severity === "major").slice(0, 5);

  return (
    <div style={{ display: "grid", gridTemplateColumns: "1.4fr 1fr", gap: 22 }}>
      {/* Hero score */}
      <Card>
        <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", marginBottom: 24 }}>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 8 }}>Overall quality score</div>
            <div style={{ display: "flex", alignItems: "baseline", gap: 14 }}>
              <div style={{ fontFamily: fonts.display, fontSize: 84, fontWeight: 600, lineHeight: 1, color: rating.color, letterSpacing: -2 }}>
                {scores.overall}
              </div>
              <div style={{ fontFamily: fonts.display, fontSize: 24, color: theme.inkMuted }}>/100</div>
            </div>
          </div>
          <Pill color={rating.color} soft={rating.soft}>{rating.label}</Pill>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 1, background: theme.rule, border: `1px solid ${theme.rule}`, borderRadius: 4, overflow: "hidden", marginBottom: 24 }}>
          {heroStats.map((s) => (
            <div key={s.label} style={{ padding: "16px 18px", background: theme.parchment }}>
              <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.8, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>{s.label}</div>
              <div style={{ fontFamily: fonts.display, fontSize: 24, fontWeight: 600, color: s.color, letterSpacing: -0.5 }}>{s.value}</div>
            </div>
          ))}
        </div>

        <div>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 14 }}>Score breakdown</div>
          {scoreRows.map((row) => (
            <div key={row.label} style={{ marginBottom: 14 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 6 }}>
                <div style={{ display: "flex", alignItems: "baseline", gap: 10 }}>
                  <span style={{ fontSize: 13, fontWeight: 500, color: theme.ink }}>{row.label}</span>
                  <span style={{ fontFamily: fonts.mono, fontSize: 10, color: theme.inkMuted }}>weight {row.weight}</span>
                </div>
                <span style={{ fontFamily: fonts.display, fontSize: 16, fontWeight: 600, color: row.color }}>{row.value}</span>
              </div>
              <div style={{ height: 5, background: theme.paperDark, borderRadius: 3, overflow: "hidden" }}>
                <div style={{ width: `${Math.max(0, Math.min(100, row.value))}%`, height: "100%", background: row.color, transition: "width 0.6s ease" }} />
              </div>
            </div>
          ))}
        </div>
      </Card>

      {/* AI summary + Top issues */}
      <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
        {report.aiSummary && (
          <Card>
            <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 12 }}>
              <Sparkles size={14} color={theme.plum} />
              <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.plum }}>AI executive summary</div>
            </div>
            <p style={{ fontSize: 14, lineHeight: 1.7, color: theme.ink, margin: "0 0 14px", fontStyle: "italic" }}>
              "{report.aiSummary.summary}"
            </p>
            {report.aiSummary.top_patterns?.length > 0 && (
              <div>
                <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Key patterns</div>
                <ul style={{ margin: 0, paddingLeft: 18, fontSize: 12, color: theme.inkSoft, lineHeight: 1.7 }}>
                  {report.aiSummary.top_patterns.slice(0, 3).map((p, i) => <li key={i}>{p}</li>)}
                </ul>
              </div>
            )}
          </Card>
        )}

        <Card>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted }}>Top critical issues</div>
            <Pill color={theme.oxblood} soft={theme.oxbloodSoft}>{major} major</Pill>
          </div>
          {topCritical.length === 0 ? (
            <div style={{ padding: "20px 0", textAlign: "center", color: theme.forest, fontSize: 13 }}>
              <CheckCircle size={20} style={{ marginBottom: 6 }} /><br />
              No critical issues found.
            </div>
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              {topCritical.map((iss, i) => (
                <div key={i} style={{ padding: "10px 14px", background: theme.oxbloodSoft, borderLeft: `3px solid ${theme.oxblood}`, borderRadius: 2 }}>
                  <div style={{ fontFamily: fonts.mono, fontSize: 10, color: theme.oxblood, fontWeight: 600, marginBottom: 4 }}>
                    {iss.category} · {iss.column}{iss.row ? ` · row ${iss.row}` : ""}
                  </div>
                  <div style={{ fontSize: 12, color: theme.ink, lineHeight: 1.5 }}>{iss.description}</div>
                </div>
              ))}
            </div>
          )}
        </Card>
      </div>
    </div>
  );
};


// ─── CATEGORIES TAB ─────────────────────────────────────────────────────────
const CategoriesTab = ({ report }) => {
  const { issues } = report;

  // Aggregate by error type (code)
  const byCode = {};
  issues.forEach((iss) => {
    if (!byCode[iss.code]) {
      const def = QC[iss.code] || { name: iss.category, group: iss.group || "Other", severity: iss.severity };
      byCode[iss.code] = { code: iss.code, name: def.name, group: def.group, major: 0, minor: 0, total: 0 };
    }
    byCode[iss.code].total += 1;
    if (iss.severity === "major") byCode[iss.code].major += 1; else byCode[iss.code].minor += 1;
  });

  const tableRows = Object.values(byCode).sort((a, b) => b.total - a.total);
  const chartData = tableRows.slice(0, 12).map((r) => ({ name: r.name.length > 22 ? r.name.slice(0, 20) + "…" : r.name, Major: r.major, Minor: r.minor }));

  // Group pie data
  const byGroup = {};
  Object.values(byCode).forEach((r) => {
    byGroup[r.group] = (byGroup[r.group] || 0) + r.total;
  });
  const pieData = Object.entries(byGroup).map(([name, value]) => ({ name, value }));
  const groupColors = {
    Email: theme.oxblood, Contact: theme.teal, Company: theme.forest,
    Location: theme.ochre, Integrity: theme.plum, Content: theme.inkSoft,
    Format: theme.ink, Column: theme.oxblood,
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
      <div style={{ display: "grid", gridTemplateColumns: "1.8fr 1fr", gap: 22 }}>
        <Card>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 14 }}>
            Top error types
          </div>
          {chartData.length === 0 ? (
            <div style={{ padding: "30px 0", textAlign: "center", color: theme.inkMuted, fontSize: 13 }}>No errors to display.</div>
          ) : (
            <ResponsiveContainer width="100%" height={340}>
              <BarChart data={chartData} layout="vertical" margin={{ left: 20 }}>
                <CartesianGrid strokeDasharray="2 4" stroke={theme.rule} />
                <XAxis type="number" tick={{ fontSize: 11, fill: theme.inkMuted, fontFamily: fonts.mono }} />
                <YAxis type="category" dataKey="name" width={150} tick={{ fontSize: 11, fill: theme.ink, fontFamily: fonts.body }} />
                <Tooltip contentStyle={{ background: theme.parchment, border: `1px solid ${theme.rule}`, fontFamily: fonts.body, fontSize: 12 }} />
                <Legend wrapperStyle={{ fontFamily: fonts.body, fontSize: 12 }} />
                <Bar dataKey="Major" stackId="a" fill={theme.oxblood} />
                <Bar dataKey="Minor" stackId="a" fill={theme.ochre} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>

        <Card>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 14 }}>
            Errors by category
          </div>
          {pieData.length === 0 ? (
            <div style={{ padding: "30px 0", textAlign: "center", color: theme.inkMuted, fontSize: 13 }}>No data.</div>
          ) : (
            <ResponsiveContainer width="100%" height={340}>
              <PieChart>
                <Pie data={pieData} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={100} innerRadius={50} paddingAngle={2}>
                  {pieData.map((entry, i) => (
                    <Cell key={i} fill={groupColors[entry.name] || theme.inkMuted} />
                  ))}
                </Pie>
                <Tooltip contentStyle={{ background: theme.parchment, border: `1px solid ${theme.rule}`, fontFamily: fonts.body, fontSize: 12 }} />
                <Legend wrapperStyle={{ fontFamily: fonts.body, fontSize: 11 }} />
              </PieChart>
            </ResponsiveContainer>
          )}
        </Card>
      </div>

      <Card padded={false}>
        <div style={{ padding: "16px 22px", borderBottom: `1px solid ${theme.rule}`, fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted }}>
          Full breakdown · {tableRows.length} error types observed
        </div>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ background: theme.paperDark }}>
                <th style={{ padding: "10px 16px", textAlign: "left", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Error type</th>
                <th style={{ padding: "10px 16px", textAlign: "left", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Group</th>
                <th style={{ padding: "10px 16px", textAlign: "right", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Major</th>
                <th style={{ padding: "10px 16px", textAlign: "right", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Minor</th>
                <th style={{ padding: "10px 16px", textAlign: "right", fontFamily: fonts.mono, fontSize: 10, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Total</th>
              </tr>
            </thead>
            <tbody>
              {tableRows.map((r) => (
                <tr key={r.code} style={{ borderTop: `1px solid ${theme.ruleSoft}` }}>
                  <td style={{ padding: "10px 16px", color: theme.ink, fontWeight: 500 }}>{r.name}</td>
                  <td style={{ padding: "10px 16px" }}>
                    <Pill color={groupColors[r.group] || theme.inkMuted} soft={theme.paperDark}>{r.group}</Pill>
                  </td>
                  <td style={{ padding: "10px 16px", textAlign: "right", color: r.major ? theme.oxblood : theme.inkMuted, fontFamily: fonts.mono }}>{r.major || "—"}</td>
                  <td style={{ padding: "10px 16px", textAlign: "right", color: r.minor ? theme.ochre : theme.inkMuted, fontFamily: fonts.mono }}>{r.minor || "—"}</td>
                  <td style={{ padding: "10px 16px", textAlign: "right", fontFamily: fonts.mono, fontWeight: 600 }}>{r.total}</td>
                </tr>
              ))}
              {tableRows.length === 0 && (
                <tr><td colSpan={5} style={{ padding: "30px 16px", textAlign: "center", color: theme.inkMuted, fontStyle: "italic" }}>No errors observed.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </Card>
    </div>
  );
};


// ─── ERRORS TAB ─────────────────────────────────────────────────────────────
const ErrorsTab = ({ report, errorFilter, setErrorFilter }) => {
  const { issues } = report;

  // Build filter options
  const allCategories = useMemo(() => {
    const set = new Set(issues.map((i) => i.category).filter(Boolean));
    return Array.from(set).sort();
  }, [issues]);

  const filtered = useMemo(() => {
    return issues.filter((i) => {
      if (errorFilter.severity !== "all" && i.severity !== errorFilter.severity) return false;
      if (errorFilter.category !== "all" && i.category !== errorFilter.category) return false;
      if (errorFilter.search) {
        const q = errorFilter.search.toLowerCase();
        if (!`${i.column} ${i.description} ${i.value || ""} ${i.row || ""}`.toLowerCase().includes(q)) return false;
      }
      return true;
    });
  }, [issues, errorFilter]);

  const [page, setPage] = useState(0);
  const PAGE_SIZE = 50;
  const visible = filtered.slice(page * PAGE_SIZE, (page + 1) * PAGE_SIZE);
  const totalPages = Math.ceil(filtered.length / PAGE_SIZE);

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      {/* Filters */}
      <Card>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1.4fr", gap: 12, alignItems: "end" }}>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Search</div>
            <div style={{ position: "relative" }}>
              <Search size={12} color={theme.inkMuted} style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)" }} />
              <input
                type="text"
                value={errorFilter.search}
                onChange={(e) => { setErrorFilter({ ...errorFilter, search: e.target.value }); setPage(0); }}
                placeholder="row, column, value, description…"
                style={{
                  width: "100%", padding: "9px 12px 9px 32px",
                  background: theme.parchment, border: `1px solid ${theme.rule}`,
                  borderRadius: 4, fontSize: 12, fontFamily: fonts.body, color: theme.ink, outline: "none",
                }}
              />
            </div>
          </div>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Severity</div>
            <select
              value={errorFilter.severity}
              onChange={(e) => { setErrorFilter({ ...errorFilter, severity: e.target.value }); setPage(0); }}
              style={{ width: "100%", padding: "9px 12px", background: theme.parchment, border: `1px solid ${theme.rule}`, borderRadius: 4, fontSize: 12, fontFamily: fonts.body, color: theme.ink, outline: "none" }}
            >
              <option value="all">All severities</option>
              <option value="major">Major only</option>
              <option value="minor">Minor only</option>
            </select>
          </div>
          <div>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 6 }}>Error type</div>
            <select
              value={errorFilter.category}
              onChange={(e) => { setErrorFilter({ ...errorFilter, category: e.target.value }); setPage(0); }}
              style={{ width: "100%", padding: "9px 12px", background: theme.parchment, border: `1px solid ${theme.rule}`, borderRadius: 4, fontSize: 12, fontFamily: fonts.body, color: theme.ink, outline: "none" }}
            >
              <option value="all">All types</option>
              {allCategories.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
        </div>
        <div style={{ marginTop: 14, display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 12, color: theme.inkMuted }}>
          <span>Showing <strong style={{ color: theme.ink }}>{filtered.length}</strong> of {issues.length} issues</span>
          {(errorFilter.severity !== "all" || errorFilter.category !== "all" || errorFilter.search) && (
            <button
              onClick={() => { setErrorFilter({ severity: "all", category: "all", search: "" }); setPage(0); }}
              style={{ background: "transparent", border: "none", color: theme.teal, fontFamily: fonts.body, fontSize: 12, cursor: "pointer", textDecoration: "underline" }}
            >
              Clear filters
            </button>
          )}
        </div>
      </Card>

      {/* Table */}
      <Card padded={false}>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
            <thead>
              <tr style={{ background: theme.paperDark, position: "sticky", top: 0 }}>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, width: 60 }}>Row</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Column</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Error type</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, width: 90 }}>Severity</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Description</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Suggested fix</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, width: 80 }}>Source</th>
              </tr>
            </thead>
            <tbody>
              {visible.map((iss, i) => (
                <tr key={i} style={{ borderTop: `1px solid ${theme.ruleSoft}`, background: iss.severity === "major" ? "rgba(156, 42, 42, 0.02)" : "transparent" }}>
                  <td style={{ padding: "10px 14px", fontFamily: fonts.mono, color: theme.inkMuted }}>{iss.row || "—"}</td>
                  <td style={{ padding: "10px 14px", fontWeight: 500 }}>{iss.column || "—"}</td>
                  <td style={{ padding: "10px 14px", color: theme.inkSoft, fontWeight: 500 }}>{iss.category}</td>
                  <td style={{ padding: "10px 14px" }}><SeverityBadge severity={iss.severity} /></td>
                  <td style={{ padding: "10px 14px", color: theme.ink, lineHeight: 1.5 }}>{iss.description}</td>
                  <td style={{ padding: "10px 14px", color: theme.inkMuted, fontStyle: "italic", fontSize: 11, lineHeight: 1.5 }}>{iss.fix || "—"}</td>
                  <td style={{ padding: "10px 14px" }}><SourcePill source={iss.source} /></td>
                </tr>
              ))}
              {visible.length === 0 && (
                <tr><td colSpan={7} style={{ padding: "40px 16px", textAlign: "center", color: theme.inkMuted, fontStyle: "italic" }}>No issues match the current filters.</td></tr>
              )}
            </tbody>
          </table>
        </div>
        {totalPages > 1 && (
          <div style={{ padding: "12px 22px", borderTop: `1px solid ${theme.rule}`, display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 12, color: theme.inkMuted, fontFamily: fonts.mono }}>
            <span>Page {page + 1} of {totalPages}</span>
            <div style={{ display: "flex", gap: 8 }}>
              <button onClick={() => setPage((p) => Math.max(0, p - 1))} disabled={page === 0}
                style={{ padding: "6px 12px", background: "transparent", border: `1px solid ${theme.rule}`, borderRadius: 3, cursor: page === 0 ? "not-allowed" : "pointer", color: page === 0 ? theme.inkMuted : theme.ink, fontFamily: fonts.body, fontSize: 11, opacity: page === 0 ? 0.5 : 1 }}>← Prev</button>
              <button onClick={() => setPage((p) => Math.min(totalPages - 1, p + 1))} disabled={page >= totalPages - 1}
                style={{ padding: "6px 12px", background: "transparent", border: `1px solid ${theme.rule}`, borderRadius: 3, cursor: page >= totalPages - 1 ? "not-allowed" : "pointer", color: page >= totalPages - 1 ? theme.inkMuted : theme.ink, fontFamily: fonts.body, fontSize: 11, opacity: page >= totalPages - 1 ? 0.5 : 1 }}>Next →</button>
            </div>
          </div>
        )}
      </Card>
    </div>
  );
};


// ─── COLUMN INSIGHTS TAB ────────────────────────────────────────────────────
const ColumnInsightsTab = ({ report }) => {
  const { columnProfiles, issues, totalRows } = report;

  const stats = columnProfiles.map((c) => {
    const colIssues = issues.filter((i) => i.column === c.header);
    const major = colIssues.filter((i) => i.severity === "major" && i.code !== "COLUMN_FULLY_EMPTY").length;
    const minor = colIssues.filter((i) => i.severity === "minor").length;
    const fillPct = Math.round(c.fillRate * 100);
    let status, statusColor;
    if (c.isFullyEmpty) { status = "Fully Empty"; statusColor = theme.oxblood; }
    else if (fillPct < 30) { status = "Sparse"; statusColor = theme.ochre; }
    else if (fillPct < 90) { status = "Partial"; statusColor = theme.teal; }
    else { status = "Fully Populated"; statusColor = theme.forest; }

    // health: 100 - penalty
    let health = 100;
    if (c.isFullyEmpty) health = 0;
    else {
      const penalty = ((major * 1.2 + minor * 0.4) * 100) / Math.max(1, totalRows);
      health = Math.max(0, Math.round(100 - penalty - (100 - fillPct) * 0.2));
    }

    return {
      header: c.header, type: c.inferredType,
      status, statusColor,
      fillPct,
      hyperlinkPct: Math.round((c.hyperlinkRate || 0) * 100),
      isFullyEmpty: c.isFullyEmpty,
      major, minor, total: colIssues.length, health,
    };
  }).sort((a, b) => a.health - b.health);

  const emptyCols = stats.filter((s) => s.isFullyEmpty);

  const healthColor = (h) => h >= 90 ? theme.forest : h >= 70 ? theme.teal : h >= 50 ? theme.ochre : theme.oxblood;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
      {emptyCols.length > 0 && (
        <Card style={{ background: theme.oxbloodSoft, borderLeft: `4px solid ${theme.oxblood}` }}>
          <div style={{ display: "flex", alignItems: "flex-start", gap: 14 }}>
            <AlertTriangle size={20} color={theme.oxblood} style={{ flexShrink: 0, marginTop: 2 }} />
            <div style={{ flex: 1 }}>
              <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600, color: theme.oxblood, marginBottom: 6 }}>
                {emptyCols.length} fully empty column{emptyCols.length === 1 ? "" : "s"} detected
              </div>
              <p style={{ fontSize: 13, color: theme.ink, lineHeight: 1.6, margin: "0 0 10px" }}>
                Per QC convention, these are flagged once at column level rather than row-by-row. Either remove them or populate the data before delivery.
              </p>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
                {emptyCols.map((c) => (
                  <Pill key={c.header} color={theme.oxblood} soft={theme.parchment}>{c.header}</Pill>
                ))}
              </div>
            </div>
          </div>
        </Card>
      )}

      <Card padded={false}>
        <div style={{ padding: "16px 22px", borderBottom: `1px solid ${theme.rule}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted }}>
            Column health · {stats.length} columns
          </div>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, color: theme.inkMuted }}>sorted by health (worst first)</div>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
            <thead>
              <tr style={{ background: theme.paperDark }}>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Column</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Type</th>
                <th style={{ padding: "10px 14px", textAlign: "left", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Status</th>
                <th style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Fill %</th>
                <th style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Hyperlinks</th>
                <th style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Major</th>
                <th style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted }}>Minor</th>
                <th style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, width: 110 }}>Health</th>
              </tr>
            </thead>
            <tbody>
              {stats.map((s) => (
                <tr key={s.header} style={{ borderTop: `1px solid ${theme.ruleSoft}` }}>
                  <td style={{ padding: "10px 14px", fontWeight: 500, color: theme.ink }}>{s.header}</td>
                  <td style={{ padding: "10px 14px", fontFamily: fonts.mono, fontSize: 11, color: theme.inkMuted }}>{s.type}</td>
                  <td style={{ padding: "10px 14px" }}>
                    <Pill color={s.statusColor} soft={s.statusColor === theme.oxblood ? theme.oxbloodSoft : s.statusColor === theme.ochre ? theme.ochreSoft : s.statusColor === theme.teal ? theme.tealSoft : theme.forestSoft}>{s.status}</Pill>
                  </td>
                  <td style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, color: theme.inkSoft }}>{s.fillPct}%</td>
                  <td style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, color: s.hyperlinkPct ? theme.teal : theme.inkMuted }}>
                    {s.hyperlinkPct ? `${s.hyperlinkPct}%` : "—"}
                  </td>
                  <td style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, color: s.major ? theme.oxblood : theme.inkMuted }}>{s.major || "—"}</td>
                  <td style={{ padding: "10px 14px", textAlign: "right", fontFamily: fonts.mono, color: s.minor ? theme.ochre : theme.inkMuted }}>{s.minor || "—"}</td>
                  <td style={{ padding: "10px 14px", textAlign: "right" }}>
                    <div style={{ display: "inline-flex", alignItems: "center", gap: 8 }}>
                      <div style={{ width: 60, height: 4, background: theme.paperDark, borderRadius: 2, overflow: "hidden" }}>
                        <div style={{ width: `${s.health}%`, height: "100%", background: healthColor(s.health) }} />
                      </div>
                      <span style={{ fontFamily: fonts.display, fontSize: 14, fontWeight: 600, color: healthColor(s.health), minWidth: 28, textAlign: "right" }}>{s.health}</span>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </Card>
    </div>
  );
};


// ─── RECOMMENDATIONS TAB ────────────────────────────────────────────────────
const RecommendationsTab = ({ report }) => {
  const { aiSummary, aiRecommendations, issues, columnProfiles } = report;

  // Errors by column for chart
  const colCounts = {};
  issues.forEach((iss) => {
    if (!iss.column || iss.code === "COLUMN_FULLY_EMPTY") return;
    colCounts[iss.column] = (colCounts[iss.column] || 0) + 1;
  });
  const chartData = Object.entries(colCounts)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 10)
    .map(([name, count]) => ({ name: name.length > 18 ? name.slice(0, 16) + "…" : name, errors: count }));

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
      {(aiSummary || (aiRecommendations && aiRecommendations.length > 0)) ? (
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 22 }}>
          {aiSummary?.top_patterns?.length > 0 && (
            <Card style={{ borderLeft: `4px solid ${theme.plum}` }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 14 }}>
                <Sparkles size={14} color={theme.plum} />
                <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.plum }}>Detected patterns</div>
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                {aiSummary.top_patterns.map((p, i) => (
                  <div key={i} style={{ padding: "12px 14px", background: theme.plumSoft, borderRadius: 4 }}>
                    <div style={{ display: "flex", alignItems: "flex-start", gap: 10 }}>
                      <div style={{ fontFamily: fonts.display, fontSize: 16, fontWeight: 700, color: theme.plum, lineHeight: 1, minWidth: 18 }}>{i + 1}</div>
                      <div style={{ fontSize: 13, color: theme.ink, lineHeight: 1.6 }}>{p}</div>
                    </div>
                  </div>
                ))}
              </div>
            </Card>
          )}

          {aiSummary?.recommendations?.length > 0 && (
            <Card style={{ borderLeft: `4px solid ${theme.forest}` }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 14 }}>
                <Target size={14} color={theme.forest} />
                <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.forest }}>Recommendations</div>
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                {aiSummary.recommendations.map((r, i) => (
                  <div key={i} style={{ padding: "12px 14px", background: theme.forestSoft, borderRadius: 4 }}>
                    <div style={{ display: "flex", alignItems: "flex-start", gap: 10 }}>
                      <CheckCircle size={14} color={theme.forest} style={{ flexShrink: 0, marginTop: 2 }} />
                      <div style={{ fontSize: 13, color: theme.ink, lineHeight: 1.6 }}>{r}</div>
                    </div>
                  </div>
                ))}
              </div>
            </Card>
          )}

          {aiRecommendations && aiRecommendations.length > 0 && (
            <Card style={{ gridColumn: "1 / -1" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 12 }}>
                <Cpu size={14} color={theme.teal} />
                <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.teal }}>AI observations during validation</div>
              </div>
              <ul style={{ margin: 0, paddingLeft: 20, fontSize: 13, color: theme.inkSoft, lineHeight: 1.8 }}>
                {aiRecommendations.map((r, i) => <li key={i}>{r}</li>)}
              </ul>
            </Card>
          )}
        </div>
      ) : (
        <Card>
          <div style={{ padding: "30px 0", textAlign: "center", color: theme.inkMuted }}>
            <Sparkles size={24} color={theme.inkMuted} style={{ marginBottom: 10, opacity: 0.5 }} /><br />
            <div style={{ fontSize: 14, marginBottom: 4 }}>No AI insights available.</div>
            <div style={{ fontSize: 12 }}>Enable AI semantic checks at configure stage to generate recommendations.</div>
          </div>
        </Card>
      )}

      {chartData.length > 0 && (
        <Card>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 14 }}>
            Error frequency by column · top 10
          </div>
          <ResponsiveContainer width="100%" height={300}>
            <BarChart data={chartData}>
              <CartesianGrid strokeDasharray="2 4" stroke={theme.rule} />
              <XAxis dataKey="name" tick={{ fontSize: 10, fill: theme.inkMuted, fontFamily: fonts.mono }} angle={-25} textAnchor="end" height={70} />
              <YAxis tick={{ fontSize: 11, fill: theme.inkMuted, fontFamily: fonts.mono }} />
              <Tooltip contentStyle={{ background: theme.parchment, border: `1px solid ${theme.rule}`, fontFamily: fonts.body, fontSize: 12 }} />
              <Bar dataKey="errors" fill={theme.teal} />
            </BarChart>
          </ResponsiveContainer>
        </Card>
      )}
    </div>
  );
};


// ─── SCORECARD TAB ──────────────────────────────────────────────────────────
const ScorecardTab = ({ report }) => {
  const { scores, columnProfiles, issues, totalRows, config, introMeta } = report;

  const radarData = [
    { axis: "Accuracy",     value: scores.accuracy,     fullMark: 100 },
    { axis: "Completeness", value: scores.completeness, fullMark: 100 },
    { axis: "Consistency",  value: scores.consistency,  fullMark: 100 },
    { axis: "Reliability",  value: scores.reliability,  fullMark: 100 },
  ];

  const reliabilityIssues = issues.filter((i) =>
    ["DUPLICATE_LEAD","COPY_PASTE","INCORRECT_DETAILS","COMPANY_NOT_RELEVANT","WEBSITE_NOT_WORKING","LINKEDIN_NOT_ACCESS"].includes(i.code)
  ).length;
  const reliabilityRate = totalRows > 0 ? Math.round((reliabilityIssues / totalRows) * 1000) / 10 : 0;

  const rating = ratingFromScore(scores.overall);

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 22 }}>
        <Card>
          <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 14 }}>
            Quality dimensions
          </div>
          <ResponsiveContainer width="100%" height={320}>
            <RadarChart data={radarData}>
              <PolarGrid stroke={theme.rule} />
              <PolarAngleAxis dataKey="axis" tick={{ fontSize: 12, fill: theme.ink, fontFamily: fonts.body }} />
              <PolarRadiusAxis angle={90} domain={[0, 100]} tick={{ fontSize: 10, fill: theme.inkMuted, fontFamily: fonts.mono }} />
              <Radar name="Score" dataKey="value" stroke={theme.teal} fill={theme.teal} fillOpacity={0.35} strokeWidth={2} />
              <Tooltip contentStyle={{ background: theme.parchment, border: `1px solid ${theme.rule}`, fontFamily: fonts.body, fontSize: 12 }} />
            </RadarChart>
          </ResponsiveContainer>
        </Card>

        <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
          <Card style={{ background: rating.soft, borderLeft: `4px solid ${rating.color}` }}>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: rating.color, marginBottom: 8 }}>Overall verdict</div>
            <div style={{ display: "flex", alignItems: "baseline", gap: 16, marginBottom: 10 }}>
              <div style={{ fontFamily: fonts.display, fontSize: 56, fontWeight: 600, color: rating.color, lineHeight: 1, letterSpacing: -1 }}>{scores.overall}</div>
              <div style={{ fontFamily: fonts.display, fontSize: 22, fontWeight: 500, color: rating.color }}>{rating.label}</div>
            </div>
            <p style={{ fontSize: 13, color: theme.ink, lineHeight: 1.6, margin: 0 }}>
              Weighted: Accuracy 40% · Completeness 25% · Consistency 15% · Reliability 20%.
              {scores.overall >= 92 && " Dataset is delivery-ready."}
              {scores.overall >= 80 && scores.overall < 92 && " Minor cleanup recommended before delivery."}
              {scores.overall >= 65 && scores.overall < 80 && " Significant remediation required."}
              {scores.overall < 65 && " Heavy remediation needed before this can be shipped."}
            </p>
          </Card>

          <Card>
            <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 12 }}>Reliability index</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
              <div>
                <div style={{ fontFamily: fonts.display, fontSize: 28, fontWeight: 600, color: theme.plum, marginBottom: 2 }}>{reliabilityIssues}</div>
                <div style={{ fontSize: 11, color: theme.inkMuted }}>Integrity & external issues</div>
              </div>
              <div>
                <div style={{ fontFamily: fonts.display, fontSize: 28, fontWeight: 600, color: theme.plum, marginBottom: 2 }}>{reliabilityRate}%</div>
                <div style={{ fontSize: 11, color: theme.inkMuted }}>Of records affected</div>
              </div>
            </div>
            <div style={{ marginTop: 12, paddingTop: 12, borderTop: `1px solid ${theme.ruleSoft}`, fontSize: 11, color: theme.inkMuted, lineHeight: 1.6 }}>
              Tracks duplicates, copy-paste mistakes, dead websites, and inaccessible LinkedIn profiles — the highest-cost failure modes downstream.
            </div>
          </Card>
        </div>
      </div>

      <Card>
        <div style={{ fontFamily: fonts.mono, fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 14 }}>Audit configuration</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 1, background: theme.rule, border: `1px solid ${theme.rule}`, borderRadius: 4, overflow: "hidden" }}>
          <div style={{ padding: "14px 18px", background: theme.parchment }}>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>Mandatory fields</div>
            <div style={{ fontFamily: fonts.display, fontSize: 22, fontWeight: 600 }}>{config.requiredFields?.length || 0}</div>
            <div style={{ fontSize: 11, color: theme.inkMuted, marginTop: 4, lineHeight: 1.4 }}>
              {(config.requiredFields || []).slice(0, 3).join(", ")}{(config.requiredFields?.length || 0) > 3 ? "…" : ""}
            </div>
          </div>
          <div style={{ padding: "14px 18px", background: theme.parchment }}>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>Target seniority</div>
            <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600 }}>{config.targetTier === "decision_maker" ? "DMs only" : "Any role"}</div>
          </div>
          <div style={{ padding: "14px 18px", background: theme.parchment }}>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>AI engine</div>
            <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600, color: config.enableAI ? theme.forest : theme.inkMuted }}>
              {config.enableAI ? "Active" : "Off"}
            </div>
          </div>
          <div style={{ padding: "14px 18px", background: theme.parchment }}>
            <div style={{ fontFamily: fonts.mono, fontSize: 9, letterSpacing: 1.5, textTransform: "uppercase", color: theme.inkMuted, marginBottom: 4 }}>Web verification</div>
            <div style={{ fontFamily: fonts.display, fontSize: 18, fontWeight: 600, color: config.enableExternal ? theme.forest : theme.inkMuted }}>
              {config.enableExternal ? "Active" : "Off"}
            </div>
          </div>
        </div>
        {introMeta && introMeta.mandatoryFields && introMeta.mandatoryFields.length > 0 && (
          <div style={{ marginTop: 14, padding: "10px 14px", background: theme.parchment, border: `1px dashed ${theme.rule}`, borderRadius: 4, fontSize: 12, color: theme.inkMuted, lineHeight: 1.6 }}>
            <Info size={11} style={{ display: "inline", marginRight: 6, verticalAlign: -1 }} />
            Project brief specified <strong style={{ color: theme.ink }}>{introMeta.mandatoryFields.length}</strong> mandatory field{introMeta.mandatoryFields.length === 1 ? "" : "s"}: {introMeta.mandatoryFields.join(", ")}.
          </div>
        )}
      </Card>
    </div>
  );
};
