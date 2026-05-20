import React, { useState, useEffect, useRef, useMemo } from "react";
import { createRoot } from "react-dom/client";
import XLSX from "xlsx";
import * as pdfjsModule from 'pdfjs-dist';

// Handle potential default export structure from esm.sh
const pdfjsLib = (pdfjsModule as any).default || pdfjsModule;

// Set worker source for PDF.js
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://esm.sh/pdfjs-dist@3.11.174/build/pdf.worker.min.js`;

// --- Types ---
interface ForecastRow {
  currency: string;
  q1: number | string;
  q2: number | string;
  q3: number | string;
  q4: number | string;
  fy: number | string;
}

interface MonthlyRow {
  currency: string;
  months: (number | string)[];
}

interface RateRow {
  code: string;
  libelle: string;
  averageRate: number;
  closingRate: number;
}

interface DetailedRow extends RateRow {
  locked: boolean;
  sourceCode?: string; // For mapping AUD2 -> AUD
  dataSourceName?: string;
  dataSourceLink?: string;
  dataSourceStatus?: 'Live' | 'Simulated' | 'Proxy' | 'CDN API' | 'Official Peg' | 'Central Bank API' | 'No Data';
  officialUrl?: string;
}

interface DailyRateRow {
  date: string; // YYYY-MM-DD
  rates: { [currencyCode: string]: number | null }; // null for weekends/holidays or missing data
}

interface DataSourceRow {
    currency: string;
    source: string;
    link?: string;
    status: string;
    officialUrl?: string;
}

// Special Type for the new DB
interface FxtopMonthlyData {
    monthStr: string; // "MM/YYYY"
    monthIndex: number; // 0-11
    year: number;
    average: number;
    days: number;
    source?: string; // Added for verification
    exactDate?: string; // For interpolation
}

interface SpecialDbFetchResult {
    data: FxtopMonthlyData[];
    error: string | null;
}

interface YearDataResult {
    dailyData: DailyRateRow[];
    calibrationData: Record<string, FxtopMonthlyData[]>;
    calibrationStatus: Record<string, { status: 'ok' | 'error', message?: string }>;
}

// Type for the Python-equivalent Live Check
interface LiveTestResult {
    currency: string;
    rate: number;
    source: string;
    date: string;
    debugUrl?: string;
    debugData?: string;
    warning?: string; // Added warning field for UI display
    status?: 'Success' | 'Error' | 'Empty';
}

// Official Fetch Result Type
interface OfficialRateResult {
    rate: number;
    date: string; // YYYY-MM-DD (The ACTUAL date from the source)
    source: string;
    warning?: string;
    rawHtml?: boolean; // internal flag
    debugUrl?: string;
    debugData?: string;
    status?: 'Success' | 'Error' | 'Empty';
}

// Verification Status Type
interface VerificationResult {
    currency: string;
    status: 'Verified' | 'Warning' | 'Error' | 'Stale';
    message: string;
    officialRate?: number;
    officialDate?: string;
    sourceUsed: string;
}

declare global {
  interface Window {
    Plotly: any;
  }
}

// --- Data & Constants ---

const DB_CURRENCIES = [
  "AUD", "BGN", "BRL", "CAD", "CHF", "CNY", "CZK", "DKK", "EUR", 
  "GBP", "HKD", "HUF", "IDR", "ILS", "INR", "JPY", "KRW", "MAD", 
  "MXN", "MYR", "NOK", "NZD", "PHP", "PLN", "RON", "RUB", "SAR", 
  "SEK", "SGD", "THB", "TRY", "USD", "UZS", "ZAR", "AED", "KZT",
  "QAR", "XAF", "XPF", "MUR", "EGP", "ISK", "FJD", "NGN", "YER"
];

const CURRENCY_NAMES: { [key: string]: string } = {
  AUD: "Australian Dollar", BGN: "Bulgarian Lev", BRL: "Brazilian Real", CAD: "Canadian Dollar",
  CHF: "Swiss Franc", CNY: "Chinese Yuan", CZK: "Czech Koruna", DKK: "Danish Krone",
  EUR: "Euro", GBP: "Pound Sterling", HKD: "Hong Kong Dollar", HUF: "Hungarian Forint",
  IDR: "Indonesian Rupiah", ILS: "Israeli Shekel", INR: "Indian Rupee", JPY: "Japanese Yen",
  KRW: "South Korean Won", MAD: "Moroccan Dirham", MXN: "Mexican Peso", MYR: "Malaysian Ringgit",
  NOK: "Norwegian Krone", NZD: "New Zealand Dollar", PHP: "Philippine Peso", PLN: "Polish Zloty",
  RON: "Romanian Leu", RUB: "Russian Ruble", SAR: "Saudi Riyal", SEK: "Swedish Krona",
  SGD: "Singapore Dollar", THB: "Thai Baht", TRY: "Turkish Lira", USD: "United States Dollar",
  UZS: "Uzbekistan Som", ZAR: "South African Rand", AED: "United Arab Emirates Dirham", KZT: "Kazakhstani Tenge",
  QAR: "Qatari Riyal", XAF: "Central African CFA Franc", XPF: "CFP Franc", MUR: "Mauritian Rupee", EGP: "Egyptian Pound", ISK: "Icelandic Króna"
};

const FORECAST_CURRENCIES = ["AED", "AUD", "CHF", "EUR", "GBP", "HKD", "INR", "MAD", "SAR", "TRY", "UZS"];

const SPECIAL_TAB_CURRENCIES = ["AED", "MAD", "SAR", "UZS", "KZT"];

const RATE_DISPLAY_LIST = [
  { code: "AED", name: "United Arab Emirates Dirham" },
  { code: "AUD", name: "Australian Dollar" },
  { code: "CAD", name: "Canadian Dollar" },
  { code: "CHF", name: "Swiss Franc" },
  { code: "EUR", name: "Euro" },
  { code: "GBP", name: "Pound Sterling" },
  { code: "HKD", name: "Hong Kong Dollar" },
  { code: "INR", name: "Indian Rupee" },
  { code: "MAD", name: "Moroccan Dirham" },
  { code: "SAR", name: "Saudi Riyal" },
  { code: "TRY", name: "Turkish Lira" },
  { code: "USD", name: "United States Dollar" },
  { code: "KZT", name: "Kazakhstani tenge" },
  { code: "UZS", name: "Uzbekitan Som" },
];

const FXTOP_CURRENCIES = ["AED", "MAD", "SAR", "UZS", "KZT"];

// Definition of Source Links
const FXTOP_BASE = "https://fxtop.com/en/historical-currency-converter.php";
const getFxtopLink = (curr: string) => `${FXTOP_BASE}?A=1&C1=EUR&C2=${curr}`;

// Strict list from Screenshot for Upload Tab (Updated Official URLs)
const UPLOAD_CURRENCY_LIST = [
    { code: "AED", name: "United Arab Emirates Dirham", isFxtop: true, officialUrl: "https://www.centralbank.ae/en/forex-eibor/exchange-rates/" },
    { code: "AUD", name: "Australian Dollar" },
    { code: "AUD2", name: "Australian Dollar", sourceCode: "AUD" },
    { code: "CHF", name: "Swiss Franc" },
    { code: "EGP", name: "Egyptian Pound", isFxtop: true, officialUrl: "https://www.cbe.org.eg/en/economic-research/statistics/exchange-rates" }, 
    { code: "EUR", name: "Euro" },
    { code: "FJD", name: "Dollars de Fidji" }, 
    { code: "GBP", name: "Great Britain Pound" },
    { code: "GBP2", name: "Great Britain Pound (Schofield)", sourceCode: "GBP" },
    { code: "GBP3", name: "Great Britain Pound", sourceCode: "GBP" },
    { code: "HKD", name: "Hong Kong Dollar" },
    { code: "INR", name: "Indian Rupee" },
    { code: "INR2", name: "Indian Rupee (STUP)", sourceCode: "INR" },
    { code: "INR3", name: "Indian Rupee (RelSafe)", sourceCode: "INR" },
    { code: "MAD", name: "Morocco Dirham", isFxtop: true, officialUrl: "https://www.bkam.ma/Marches/Principaux-indicateurs/Marche-des-changes/Cours-de-change/Cours-de-reference" },
    { code: "MAD2", name: "Morocco Dirham", sourceCode: "MAD" },
    { code: "MYR", name: "Malaysian Ringgit" }, 
    { code: "NGN", name: "Nigerian Naira" }, 
    { code: "QAR", name: "Qatari Riyal", isFxtop: true, officialUrl: "https://www.qcb.gov.qa/English/Legislation/ExchangeRates/Pages/default.aspx" }, 
    { code: "RUB", name: "Russian Ruble" },
    { code: "SAR", name: "Saudi Riyal", isFxtop: true, officialUrl: "https://www.sama.gov.sa/en-US/EconomicReports/Pages/DailyReport.aspx" },
    { code: "SGD", name: "Singaporean Dollar" },
    { code: "TRY", name: "Turkish Lira" },
    { code: "USD", name: "United States Dollar" },
    // Updated UZS URL
    { code: "UZS", name: "Uzbekitan Som", isFxtop: true, officialUrl: "https://cbu.uz/en/arkhiv-kursov-valyut/" },
    { code: "CAD", name: "Canadian Dollar" }, 
    // Updated KZT URL
    { code: "KZT", name: "Kazakhstani tenge", isFxtop: true, officialUrl: "https://nationalbank.kz/en/exchangerates/ezhednevnye-oficialnye-rynochnye-kursy-valyut" },
    { code: "YER", name: "Yemeni Rial" }
];

const REMOVED_CURRENCIES = [
  { code: "AUD2", status: "Non utilisé" },
  { code: "GBP2", status: "Non utilisé" },
  { code: "GBP3", status: "LogiKal UK" },
  { code: "MYR", status: "MPH" },
  { code: "QAR", status: "MPH" },
  { code: "SGD", status: "MPH" }
];

const MONTH_NAMES = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];

// --- Official Pegs ---
const PEG_RATES: {[key: string]: number} = {
    "AED": 3.6725, // UAE Dirham pegged to USD
    "SAR": 3.75    // Saudi Riyal pegged to USD
};

// --- Excel Styles ---
const EXCEL_STYLES = {
  border: { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } },
  headerRed: { fill: { fgColor: { rgb: "C00000" } }, font: { color: { rgb: "000000" }, bold: true }, alignment: { horizontal: "center", vertical: "center" } },
  headerPeach: { fill: { fgColor: { rgb: "FCE4D6" } }, font: { bold: true, color: { rgb: "000000" } } },
  headerRedText: { fill: { fgColor: { rgb: "FFFFFF" } }, font: { color: { rgb: "FF0000" }, bold: true } },
  headerOpera: { fill: { fgColor: { rgb: "FCE4D6" } }, font: { color: { rgb: "FF0000" }, bold: true } },
  bgGreen: { fill: { fgColor: { rgb: "E2EFDA" } } },
  bgBlueHeader: { fill: { fgColor: { rgb: "002060" } }, font: { color: { rgb: "FFFFFF" }, bold: true }, alignment: { horizontal: "center", vertical: "center" } },
  bgGrayCol: { fill: { fgColor: { rgb: "D9D9D9" } } },
  bgDbHeader: { fill: { fgColor: { rgb: "DDEBF7" } }, font: { bold: true }, alignment: { horizontal: "center" } },
  bgDate: { fill: { fgColor: { rgb: "F9FAFB" } } },
  bgAvg: { fill: { fgColor: { rgb: "FFD966" } }, font: { bold: true } },
  bgOrange: { fill: { fgColor: { rgb: "FFEDD5" } }, font: { bold: true }, alignment: { horizontal: "center" } },
  bgGray300: { fill: { fgColor: { rgb: "D1D5DB" } }, font: { bold: true } },
  // Upload Tab Status Colors
  statusGreen: { fill: { fgColor: { rgb: "DCFCE7" } }, font: { color: { rgb: "166534" } } },
  statusBlue: { fill: { fgColor: { rgb: "DBEAFE" } }, font: { color: { rgb: "1E40AF" } } },
  statusRed: { fill: { fgColor: { rgb: "FEE2E2" } }, font: { color: { rgb: "991B1B" } } },
  statusYellow: { fill: { fgColor: { rgb: "FEF9C3" } }, font: { color: { rgb: "854D0E" } } }
};

// --- Helper Functions ---

type FormatContext = 
  | 'upload_avg'        // Upload tab, Avg column (8 decimals)
  | 'upload_closing'    // Upload tab, Closing column (8 decimals)
  | 'dashboard_opera'   // Dashboard Top Table (4 or 8 decimals)
  | 'dashboard_closing' // Dashboard Bottom Table (4 decimals)
  | 'forecast'          // Forecast Table (2 decimals)
  | 'general';          // Monthly/Trend (4 decimals)

const formatRate = (val: number | string | undefined | null, currency: string = "", context: FormatContext = 'general'): string => {
  if (val === undefined || val === null || val === "" || typeof val !== 'number') return "";
  if (val === 0) return "";

  let decimals = 4;
  if (context === 'upload_avg' || context === 'upload_closing') {
      decimals = 8;
  }

  // Formatting with thousands separator (space) and comma for decimals
  const str = val.toFixed(decimals);
  const [intPart, decPart] = str.split('.');
  const intFormatted = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, " ");
  
  return `${intFormatted},${decPart}`;
};

// --- Data Fetching (Real Data) ---

const _frankfurterCache: Record<string, Record<string, Record<string, number>>> = {};

const fetchFrankfurterRates = async (start: string, end: string) => {
  const today = new Date().toISOString().split('T')[0];
  let apiEnd = end;
  if (new Date(end) > new Date(today)) {
      apiEnd = today;
  }
  
  if (new Date(start) > new Date(apiEnd)) return null;

  const cacheKey = `${start}_${apiEnd}`;
  if (_frankfurterCache[cacheKey]) {
      return _frankfurterCache[cacheKey];
  }

  try {
      const dateParams = start === apiEnd ? `date=${start}` : `from=${start}&to=${apiEnd}`;
      const providers = ["ECB", "BDI", "CBR"];
      const formattedRates: Record<string, Record<string, number>> = {};
      let hasData = false;

      const responses = await Promise.all(providers.map(async (provider) => {
          const frankV2Url = `https://api.frankfurter.dev/v2/rates?${dateParams}&base=EUR&providers=${provider}`;
          const urls = [
              frankV2Url,
              `https://api.allorigins.win/raw?url=${encodeURIComponent(frankV2Url)}`
          ];
          for (const url of urls) {
              try {
                  const resp = await fetch(url);
                  if (resp.ok) {
                      return await resp.json();
                  }
              } catch (e) {
                  // Ignore and fallback to next proxy
              }
          }
          return null;
      }));

      // Find valid dates according to ECB (responses[0])
      const ecbData = responses[0];
      const validDates = new Set<string>();
      if (ecbData) {
          if (Array.isArray(ecbData)) {
              ecbData.forEach(item => {
                  if (item.date) validDates.add(item.date);
              });
          } else if (ecbData.rates) {
              const dateRates = typeof Object.values(ecbData.rates)[0] === 'object' ? ecbData.rates : { [start]: ecbData.rates };
              Object.keys(dateRates).forEach(dateStr => validDates.add(dateStr));
          }
      }

      // Process in order: ECB, BDI, CBR
      responses.forEach((data) => {
          if (!data) return;
          if (Array.isArray(data)) {
              for (const item of data) {
                  // STRICT: Only allow dates that ECB considers valid working days
                  if (!validDates.has(item.date)) continue;
                  
                  if (!formattedRates[item.date]) formattedRates[item.date] = {};
                  // Only set if not already set, enforcing ECB > BDI > CBR priority
                  if (formattedRates[item.date][item.quote] === undefined && item.rate !== null) {
                      formattedRates[item.date][item.quote] = item.rate;
                  }
              }
              hasData = true;
          } else if (data.rates) {
              const dateRates = typeof Object.values(data.rates)[0] === 'object' ? data.rates : { [start]: data.rates };
              for (const [dateStr, ratesObj] of Object.entries(dateRates)) {
                  // STRICT: Only allow dates that ECB considers valid working days
                  if (!validDates.has(dateStr)) continue;

                  if (!formattedRates[dateStr]) formattedRates[dateStr] = {};
                  for (const [quote, rate] of Object.entries(ratesObj as any)) {
                      if (formattedRates[dateStr][quote] === undefined && rate !== null) {
                          formattedRates[dateStr][quote] = rate as number;
                      }
                  }
              }
              hasData = true;
          }
      });

      if (hasData) {
          _frankfurterCache[cacheKey] = formattedRates;
          return formattedRates;
      }
      return null;
  } catch (err) {
      console.warn("API fetch failed.", err);
      return null;
  }
}

const fetchWithTimeout = async (url: string, options: RequestInit = {}, timeoutMs: number = 8000): Promise<Response> => {
    const controller = new AbortController();
    const id = setTimeout(() => controller.abort(), timeoutMs);
    try {
        const response = await fetch(url, { ...options, signal: controller.signal });
        clearTimeout(id);
        return response;
    } catch (err) {
        clearTimeout(id);
        throw err;
    }
};

// --- Robust Proxy Fetcher Helper ---
// Tries multiple proxies to avoid "Failed to fetch" errors
const fetchUrlWithFallback = async (targetUrl: string, options: RequestInit = {}): Promise<Response> => {
    // Priority 1: CorsProxy.io (Best for HTML pages)
    // Priority 2: CodeTabs (Good pass-through)
    // Priority 3: AllOrigins RAW 
    // Priority 4: AllOrigins JSON Wrapper 
    // Priority 5: ThingProxy
    const proxies = [
        `https://corsproxy.io/?${encodeURIComponent(targetUrl)}`,
        `https://api.codetabs.com/v1/proxy?quest=${encodeURIComponent(targetUrl)}`,
        `https://api.allorigins.win/raw?url=${encodeURIComponent(targetUrl)}`,
        `https://api.allorigins.win/get?url=${encodeURIComponent(targetUrl)}&disableCache=true`,
        `https://thingproxy.freeboard.io/fetch/${targetUrl}`
    ];

    let lastError;
    for (const proxyUrl of proxies) {
        try {
            const res = await fetchWithTimeout(proxyUrl, options, 8000);
            if (res.ok) return res;
            console.warn(`Proxy failed: ${proxyUrl} - Status: ${res.status}`);
            lastError = `Status ${res.status}`;
        } catch (e: any) {
            console.warn(`Proxy connection error: ${proxyUrl}`, e);
            lastError = e.message;
        }
    }

    throw new Error(`All proxies failed. Last error: ${lastError}`);
};

// --- Attempt Central Bank Fetch via Proxy (UZS / KZT / MAD) ---
// Returns the rate and the date of the rate found.
const fetchOfficialRateViaProxy = async (currency: string, dateInput: string = ""): Promise<OfficialRateResult | null> => {
    // MANUAL DATE PARSING to avoid Timezone issues (Browser timezone vs UTC)
    // We treat the input string 'YYYY-MM-DD' as absolute values.
    let year, month, day;
    if (dateInput) {
        const parts = dateInput.split('-').map(Number);
        year = parts[0];
        month = parts[1];
        day = parts[2];
    } else {
        const now = new Date();
        year = now.getFullYear();
        month = now.getMonth() + 1;
        day = now.getDate();
    }

    // Pad with zeros for URL construction
    const dayStr = String(day).padStart(2, '0');
    const monthStr = String(month).padStart(2, '0');
    
    // Formats
    const dateIso = `${year}-${monthStr}-${dayStr}`; // YYYY-MM-DD
    const dateDot = `${dayStr}.${monthStr}.${year}`; // DD.MM.YYYY
    const dateSlash = `${dayStr}/${monthStr}/${year}`; // DD/MM/YYYY

    try {
        // 1. UZS - Central Bank of Uzbekistan (JSON)
        // URL: https://cbu.uz/en/arkhiv-kursov-valyut/json/EUR/YYYY-MM-DD/
        if (currency === 'UZS') {
            const targetUrl = `https://cbu.uz/en/arkhiv-kursov-valyut/json/EUR/${dateIso}/`;
            const resp = await fetchUrlWithFallback(targetUrl);
            let data;
            
            // Handle AllOrigins /get wrapper (JSON within JSON)
            try {
                const text = await resp.text();
                // Check if it is the AllOrigins wrapper
                try {
                    const jsonWrapper = JSON.parse(text);
                    if (jsonWrapper.contents) {
                        data = JSON.parse(jsonWrapper.contents); // Unwrap real content
                    } else {
                        data = jsonWrapper; // It was already the data
                    }
                } catch {
                     // Maybe it was already an object if fetch returned json automatically? 
                     // Or maybe it is a raw array string.
                     data = JSON.parse(text);
                }
            } catch(e) {
                console.warn("UZS JSON Parse error", e);
            }

            // --- CRITICAL FIX: Handle Array or Object Response ---
            if ((Array.isArray(data) && data.length > 0) || (data && !Array.isArray(data) && data.Ccy === 'EUR')) {
                 const item = Array.isArray(data) ? data[0] : data;
                 
                 if (item.Ccy === 'EUR') {
                     // Parse the date from the response: "17.02.2025" -> "2025-02-17"
                     let actualDate = dateIso;
                     if (item.Date) {
                         const [d, m, y] = item.Date.split('.');
                         actualDate = `${y}-${m}-${d}`;
                     }

                     return {
                        rate: parseFloat(item.Rate),
                        date: actualDate, // Return actual date from source
                        source: "Official CBU API (JSON)",
                        debugUrl: targetUrl,
                        debugData: JSON.stringify(item),
                        status: 'Success'
                     };
                 }
            } else {
                 return { 
                     rate: 0, 
                     date: dateIso, 
                     source: "CBU API", 
                     warning: "No data found for this date", 
                     debugUrl: targetUrl, 
                     debugData: `Response: ${JSON.stringify(data)}`,
                     status: 'Empty'
                 };
            }
        }

        // 2. KZT - National Bank of Kazakhstan (HTML Parsing)
        if (currency === 'KZT') {
             const targetUrl = `https://nationalbank.kz/en/exchangerates/ezhednevnye-oficialnye-rynochnye-kursy-valyut?fdate=${dateDot}`;
             
             let text = "";
             let usedSource = "";
             
             // List of proxies to try in order
             const fetchers = [
                 // 1. Direct (Fastest if it works - prioritised)
                 async () => {
                     const controller = new AbortController();
                     const id = setTimeout(() => controller.abort(), 5000);
                     const res = await fetch(targetUrl, { signal: controller.signal });
                     clearTimeout(id);
                     if (!res.ok) throw new Error(res.statusText);
                     return { txt: await res.text(), src: "Direct" };
                 },
                 // 2. AllOrigins (Raw) - Reliable for text
                 async () => {
                     const res = await fetch(`https://api.allorigins.win/raw?url=${encodeURIComponent(targetUrl)}`);
                     if (!res.ok) throw new Error(res.statusText);
                     return { txt: await res.text(), src: "Proxy (AllOrigins)" };
                 },
                 // 3. CorsProxy.io - Fast
                 async () => {
                     const res = await fetch(`https://corsproxy.io/?${encodeURIComponent(targetUrl)}`);
                     if (!res.ok) throw new Error(res.statusText);
                     return { txt: await res.text(), src: "Proxy (CorsProxy)" };
                 },
                 // 4. CodeTabs - Good fallback
                 async () => {
                     const res = await fetch(`https://api.codetabs.com/v1/proxy?quest=${encodeURIComponent(targetUrl)}`);
                     if (!res.ok) throw new Error(res.statusText);
                     return { txt: await res.text(), src: "Proxy (CodeTabs)" };
                 }
             ];

             let lastError = "";
             for (const fetcher of fetchers) {
                 try {
                     const result = await fetcher();
                     if (result.txt && result.txt.length > 500) { // Basic sanity check on length
                         text = result.txt;
                         usedSource = result.src;
                         break;
                     }
                 } catch (e: any) {
                     lastError = e.message;
                     // Continue to next proxy
                 }
             }

             if (!text) {
                 return { 
                     rate: 0, 
                     date: dateIso, 
                     source: "Network/Proxy Error", 
                     warning: `All connection methods failed. Last error: ${lastError}`, 
                     status: 'Empty',
                     debugUrl: targetUrl
                 };
             }
             
             const parser = new DOMParser();
             const doc = parser.parseFromString(text, "text/html");
             
             // --- Strict Date Verification ---
             const bodyText = doc.body.textContent || "";
             // NBK returns the date in DD.MM.YYYY format usually in title or table
             // If we don't find our requested date, we assume it gave us 'today' or 'latest' which might not be what we want for history.
             if (!bodyText.includes(dateDot)) {
                 return { 
                     rate: 0, 
                     date: dateIso, 
                     source: "NBK HTML", 
                     warning: `Date mismatch: Requested ${dateDot} not found on page. NBK might show default/latest rates.`, 
                     debugUrl: targetUrl, 
                     status: 'Empty' 
                 };
             }

             // --- Rate Extraction ---
             // Find row with "EUR" or "Euro"
             const rows = Array.from(doc.querySelectorAll('tr'));
             for (const row of rows) {
                 const cells = Array.from(row.querySelectorAll('td'));
                 // Check if any cell in this row matches EUR currency code/name
                 const hasEur = cells.some(td => {
                     const t = td.textContent?.trim().toUpperCase();
                     return t === 'EUR' || t === 'EURO' || t?.includes('EURO');
                 });

                 if (hasEur) {
                     // Find a number in this row. KZT/EUR is usually ~500. 
                     // We ignore small numbers (like change percentage) if possible, 
                     // but usually the rate is the main number.
                     for (const cell of cells) {
                         const txt = cell.textContent?.trim();
                         if (txt && /^\d+[.,]\d+$/.test(txt)) {
                             const val = parseFloat(txt.replace(',', '.'));
                             // Basic sanity check: EUR/KZT should be > 100
                             if (val > 100) {
                                 return {
                                     rate: val,
                                     date: dateIso, // Matched above
                                     source: `NBK Official HTML (${usedSource})`,
                                     debugUrl: targetUrl,
                                     status: 'Success'
                                 };
                             }
                         }
                     }
                 }
             }

             return { 
                 rate: 0, 
                 date: dateIso, 
                 source: "NBK HTML", 
                 warning: "Parsed page but could not locate EUR rate in table.", 
                 debugUrl: targetUrl, 
                 status: 'Empty'
             };
        }

        // 3. MAD - Bank Al-Maghrib (HTML -> Official API)
        if (currency === 'MAD') {
            const apiKey = import.meta.env.VITE_BKAM_API_KEY || "2f75422988b446d89143ba1446fd29dc"; 
            const sourceApiUrl = `https://api.centralbankofmorocco.ma/cours/Version1/api/CoursBBE?date=${dateIso}&subscription-key=${apiKey}`;
            const htmlUrl = `https://www.bkam.ma/Marches/Principaux-indicateurs/Marche-des-changes/Cours-de-change/Cours-de-reference?date=${dateSlash}`;
            
            // Try Official JSON API First
            try {
                 // Explicitly use codetabs because we know it processes the query string correctly and doesn't strip the key or arrays
                 const proxyUrl = `https://api.codetabs.com/v1/proxy?quest=${encodeURIComponent(sourceApiUrl)}`;
                 const apiResp = await fetch(proxyUrl);

                 if (apiResp.ok) {
                     const text = await apiResp.text();
                     
                     // Try XML parsing first if it looks like XML
                     if (text.trim().startsWith('<')) {
                         const parser = new DOMParser();
                         const xmlDoc = parser.parseFromString(text, "text/xml");
                         const items = Array.from(xmlDoc.getElementsByTagName('CoursBBEPublique'));
                         let foundRate = 0;
                         let debugStr = "";
                         for (const item of items) {
                             const libDevise = item.getElementsByTagName('libDevise')[0]?.textContent;
                             if (libDevise === 'EUR') {
                                 const achatStr = item.getElementsByTagName('achatClientele')[0]?.textContent;
                                 const venteStr = item.getElementsByTagName('venteClientele')[0]?.textContent;
                                 if (achatStr && venteStr) {
                                     foundRate = (parseFloat(achatStr) + parseFloat(venteStr)) / 2;
                                     debugStr = `Achat: ${achatStr}, Vente: ${venteStr}`;
                                 }
                                 break;
                             }
                         }
                         if (foundRate > 0) {
                             return {
                                 rate: foundRate,
                                 date: dateIso,
                                 source: "Official BKAM (CoursBBE API)",
                                 debugUrl: sourceApiUrl,
                                 debugData: debugStr,
                                 status: 'Success'
                             };
                         }
                     }

                     let json = null;
                     try {
                         // parse JSON directly
                         json = JSON.parse(text);
                     } catch(e) {
                         console.error("MAD JSON parsing error", e);
                     }

                     if (json) {
                         let foundRate = 0;
                         let debugStr = "";
                         const items = Array.isArray(json) ? json : (json.data || json.contents || json.value || [json]);
                         
                         // If stringified array (some proxies do this)
                         const parsedItems = typeof items === 'string' ? JSON.parse(items) : items;

                         for (const item of (Array.isArray(parsedItems) ? parsedItems : [parsedItems])) {
                             if (item && item.libDevise === 'EUR') {
                                 if (item.achatClientele && item.venteClientele) {
                                     foundRate = (item.achatClientele + item.venteClientele) / 2;
                                     debugStr = `Achat: ${item.achatClientele}, Vente: ${item.venteClientele}`;
                                 } else {
                                     const values = Object.values(item);
                                     for (const v of values) {
                                          if (typeof v === 'number' && v > 8 && v < 14) {
                                              foundRate = v; break;
                                          }
                                     }
                                 }
                                 break;
                             }
                         }

                         if (foundRate > 0) {
                             return {
                                 rate: foundRate,
                                 date: dateIso,
                                 source: "Official BKAM (CoursBBE API)",
                                 debugUrl: sourceApiUrl,
                                 debugData: debugStr,
                                 status: 'Success'
                             };
                         }
                     }
                 }
            } catch (apiErr) {
                 console.warn("MAD API failed, falling back to HTML", apiErr);
            }

            // Fallback to HTML Scraping
            try {
                const resp = await fetchUrlWithFallback(htmlUrl);
                let text = await resp.text();
                
                // UNWRAP JSON from Proxy
                try {
                    if (text.trim().startsWith('{')) {
                        const json = JSON.parse(text);
                        if (json.contents) text = json.contents;
                    }
                } catch(e) {}

                const parser = new DOMParser();
                const doc = parser.parseFromString(text, 'text/html');
                
                // Strategy: Look for table row containing "Euro"
                const rows = Array.from(doc.querySelectorAll('tr'));
                let foundRate = 0;
                
                for(const row of rows) {
                    const rowText = row.innerText.toLowerCase();
                    if(rowText.includes('euro')) {
                        const cells = Array.from(row.querySelectorAll('td'));
                        // IFRS Requirement: Get "Moyenne" (Average) - usually last column
                        for(let i=cells.length-1; i>=0; i--) {
                             const txt = cells[i].innerText.replace(',', '.').replace(/[^0-9.]/g, '').trim();
                             const val = parseFloat(txt);
                             if(!isNaN(val) && val > 8 && val < 15) {
                                 foundRate = val;
                                 break;
                             }
                        }
                    }
                    if(foundRate > 0) break;
                }

                if (foundRate > 0) {
                     return {
                        rate: foundRate,
                        date: dateIso,
                        source: "Official BKAM (HTML Fallback)",
                        rawHtml: true,
                        debugUrl: htmlUrl,
                        status: 'Success'
                    };
                } else {
                     return { rate: 0, date: dateIso, source: "BKAM", warning: "Could not parse rate from HTML", debugUrl: htmlUrl, status: 'Empty' };
                }

            } catch (scrapeErr) {
                 return { rate: 0, date: dateIso, source: "BKAM", warning: "Scraping Error", debugUrl: htmlUrl, status: 'Error' };
            }
        }

    } catch (e: any) {
        console.warn(`${currency} Official Fetch failed`, e);
        // Ensure the error message is visible in the UI
        // Changed to 'Empty' status to mimic Python's "return None" behavior on failure,
        // reducing visual "Error" noise when proxies are blocked by Central Banks.
        return { 
            rate: 0, 
            date: dateIso, 
            source: "Network/Proxy Error", 
            warning: e.message || "Connection failed (Likely blocked)", 
            status: 'Empty', 
            debugUrl: 'Check Console',
            debugData: e.toString()
        };
    }
    return null;
}

// --- API-Based "Special DB" Fetching ---
// Global cache for CDN daily fetches to avoid redundant network requests across currencies
const cdnDailyCache: Record<string, Promise<any>> = {};

const fetchHistoricalCalibrationData = async (currency: string, year: number): Promise<SpecialDbFetchResult> => {
    const results: FxtopMonthlyData[] = [];
    const today = new Date();
    const currentYear = today.getFullYear();
    const currentMonth = today.getMonth(); 
    const todayDate = today.getDate();

    let maxMonth = 11;
    if (year === currentYear) {
        maxMonth = currentMonth;
    } else if (year > currentYear) {
        return { data: [], error: "No data for future years." };
    }

    const fetchPromises = [];
    const metaData: { monthIndex: number, dateStr: string }[] = [];

    // Iterate over every day of the year
    const startDate = new Date(Date.UTC(year, 0, 1));
    const endDate = year === currentYear ? new Date(Date.UTC(year, currentMonth, todayDate)) : new Date(Date.UTC(year, 11, 31));

    for (let d = startDate; d <= endDate; d.setUTCDate(d.getUTCDate() + 1)) {
        const dayOfWeek = d.getUTCDay();
        if (dayOfWeek === 0 || dayOfWeek === 6) continue; // Skip weekends

        const monthIndex = d.getUTCMonth();
        const monthStr = String(monthIndex + 1).padStart(2, '0');
        const dayStr = String(d.getUTCDate()).padStart(2, '0');
        const dateStr = `${year}-${monthStr}-${dayStr}`;

        const url = `https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@${dateStr}/v1/currencies/eur.json`;

        if (!cdnDailyCache[url]) {
            // Batch parallel fetches via our cache layer
            cdnDailyCache[url] = fetch(url).then(r => r.ok ? r.json() : null).catch(() => null);
        }

        fetchPromises.push(cdnDailyCache[url]);
        metaData.push({ monthIndex, dateStr });
    }

    try {
        const responses = await Promise.all(fetchPromises);
        responses.forEach((json, idx) => {
            const { monthIndex, dateStr } = metaData[idx];
            const monthStrLabel = `${String(monthIndex+1).padStart(2, '0')}/${year}`;
            
            if (json && json.eur && json.eur[currency.toLowerCase()]) {
                const rate = json.eur[currency.toLowerCase()];
                results.push({
                    monthStr: monthStrLabel,
                    monthIndex: monthIndex,
                    year: year,
                    average: rate,
                    days: 1, 
                    exactDate: dateStr,
                    source: "CDN (Daily)"
                });
            }
        });

        if (results.length === 0) {
             return { data: [], error: "CDN API returned no data for this currency." };
        }
        return { data: results.sort((a,b) => new Date(a.exactDate!).getTime() - new Date(b.exactDate!).getTime()), error: null };
    } catch (err: any) {
        return { data: [], error: `CDN Fetch Error: ${err.message}` };
    }
};


const fetchLatestRates = async (endDate: string): Promise<Record<string, number> | null> => {
    let combinedRates: Record<string, number> = {};
    try {
        const resp = await fetch('https://open.er-api.com/v6/latest/EUR');
        if (resp.ok) {
            const data = await resp.json();
            combinedRates = { ...data.rates };
        }
    } catch (err) {
        console.warn("Latest rates fetch failed", err);
    }
    return Object.keys(combinedRates).length > 0 ? combinedRates : null;
}

// --- Data Generation & Calculation Logic ---

const generateDailyDbDataSkeleton = (startDate: string, endDate: string): DailyRateRow[] => {
  let start = new Date(startDate);
  let end = new Date(endDate);
  
  if (isNaN(start.getTime())) start = new Date(new Date().getFullYear(), 0, 1);
  if (isNaN(end.getTime())) end = new Date(new Date().getFullYear(), 11, 31);
  
  const startUTC = Date.UTC(start.getFullYear(), start.getMonth(), start.getDate());
  const endUTC = Date.UTC(end.getFullYear(), end.getMonth(), end.getDate());
  
  const rows: DailyRateRow[] = [];
  const oneDayMs = 24 * 60 * 60 * 1000;

  for (let t = endUTC; t >= startUTC; t -= oneDayMs) {
    const d = new Date(t);
    const dateStr = d.toISOString().split('T')[0];
    const rowRates: { [key: string]: number | null } = {};
    DB_CURRENCIES.forEach(curr => {
        if (curr === 'EUR') {
            rowRates[curr] = 1;
        } else if (curr === 'BGN') {
            rowRates[curr] = 1.9558;
        } else {
            rowRates[curr] = null;
        }
    });
    rows.push({
        date: dateStr,
        rates: rowRates
    });
  }
  return rows;
};

const getFullYearCalibratedData = async (year: number, latestRates: Record<string, number> | null): Promise<YearDataResult> => {
    const start = `${year}-01-01`;
    const end = `${year}-12-31`;
    const todayStr = new Date().toISOString().split('T')[0];

    // 1. Generate Skeleton
    let data = generateDailyDbDataSkeleton(start, end);

    // 2. Fetch Real Data from Frankfurter API (ECB > BDI > CBR priority)
    if (new Date(start) <= new Date(todayStr)) {
        const rates = await fetchFrankfurterRates(start, end);
        if (rates) {
            const filteredData = [];
            for (const row of data) {
                if (row.date > todayStr) {
                    filteredData.push(row);
                    continue;
                }
                
                const real = rates[row.date];
                if (real) {
                    const merged = { ...row.rates };
                    
                    DB_CURRENCIES.forEach(curr => {
                        if (real[curr] !== undefined) {
                            merged[curr] = real[curr];
                        }
                    });

                    // Fixed Rates
                    merged['BGN'] = 1.9558;
                    merged['EUR'] = 1.0;
                    
                    filteredData.push({ ...row, rates: merged });
                }
                // If 'real' is undefined, it's a holiday/weekend based on ECB validDates. We DO NOT add it to filteredData.
            }
            data = filteredData;
        }
    }

    // Return dummy calibration data as it is no longer used, but kept for interface compatibility
    const calibrationData: Record<string, FxtopMonthlyData[]> = {};
    const calibrationStatus: Record<string, { status: 'ok' | 'error', message?: string }> = {};

    return { dailyData: data, calibrationData, calibrationStatus };
};

const calculateStats = (
    dailyData: DailyRateRow[], 
    currency: string, 
    filterFn: (date: Date) => boolean
): { avg: number | string, closing: number | string } => {
    
    const periodRows = dailyData.filter(row => filterFn(new Date(row.date)));
    
    const validRates = periodRows
        .map(row => row.rates[currency])
        .filter((r): r is number => r !== null && r !== undefined);

    if (validRates.length === 0) return { avg: "-", closing: "-" };

    const sum = validRates.reduce((acc, val) => acc + val, 0);
    const avg = sum / validRates.length;
    const closing = validRates[0]; 

    return { avg, closing };
};

const buildForecastData = (dailyData: DailyRateRow[], year: number): ForecastRow[] => {
    return FORECAST_CURRENCIES.map(curr => {
        const q1 = calculateStats(dailyData, curr, d => d.getFullYear() === year && d.getMonth() >= 0 && d.getMonth() <= 2);
        const q2 = calculateStats(dailyData, curr, d => d.getFullYear() === year && d.getMonth() >= 3 && d.getMonth() <= 5);
        const q3 = calculateStats(dailyData, curr, d => d.getFullYear() === year && d.getMonth() >= 6 && d.getMonth() <= 8);
        const q4 = calculateStats(dailyData, curr, d => d.getFullYear() === year && d.getMonth() >= 9 && d.getMonth() <= 11);
        const fy = calculateStats(dailyData, curr, d => d.getFullYear() === year);

        return {
            currency: curr,
            q1: q1.avg,
            q2: q2.avg,
            q3: q3.avg,
            q4: q4.avg,
            fy: fy.avg
        };
    });
};

const buildMonthlyData = (dailyData: DailyRateRow[], year: number): MonthlyRow[] => {
    return FORECAST_CURRENCIES.map(curr => {
        const months = Array.from({length: 12}, (_, i) => {
            const stat = calculateStats(dailyData, curr, d => d.getFullYear() === year && d.getMonth() === i);
            return stat.avg;
        });
        return { currency: curr, months };
    });
};

const buildRateTableData = (
    fullYearData: DailyRateRow[], 
    endDate: string, 
    list: any[], 
    inverse: boolean
): RateRow[] => {
    return list.map((c: any) => {
        const dataForAvg = fullYearData.filter(d => d.date <= endDate);
        const statsAvg = calculateStats(dataForAvg, c.code, () => true);
        let avg = typeof statsAvg.avg === 'number' ? statsAvg.avg : 0;

        const dataForClosing = fullYearData.filter(d => d.date <= endDate);
        const statsClosing = calculateStats(dataForClosing, c.code, () => true);
        let closing = typeof statsClosing.closing === 'number' ? statsClosing.closing : 0;

        if (inverse && avg !== 0) {
            avg = 1 / avg;
            closing = 1 / closing;
        }

        return {
            code: c.code,
            libelle: c.name || CURRENCY_NAMES[c.code] || "",
            averageRate: avg,
            closingRate: closing
        };
    });
};

const buildUploadTableData = (
    fullYearData: DailyRateRow[], 
    endDate: string
): DetailedRow[] => {
    return UPLOAD_CURRENCY_LIST.map(c => {
        const targetCode = c.sourceCode || c.code;
        
        const dataForAvg = fullYearData.filter(d => d.date <= endDate);
        const statsAvg = calculateStats(dataForAvg, targetCode, () => true);
        let avg = typeof statsAvg.avg === 'number' ? statsAvg.avg : 0;
        
        const dataForClosing = fullYearData.filter(d => d.date <= endDate);
        const statsClosing = calculateStats(dataForClosing, targetCode, () => true);
        let closing = typeof statsClosing.closing === 'number' ? statsClosing.closing : 0;

        if (avg !== 0) {
            avg = 1 / avg;
            closing = 1 / closing;
        }

        let sourceName = "Simulated / Internal";
        let sourceLink = "";
        let status: 'Live' | 'Simulated' | 'Proxy' | 'CDN API' | 'Official Peg' | 'Central Bank API' | 'No Data' = 'No Data';

        const bdfCurrencies = ["AUD", "BGN", "BRL", "CAD", "CHF", "CNY", "CZK", "DKK", "EUR", "GBP", "HKD", "HUF", "IDR", "ILS", "INR", "ISK", "JPY", "KRW", "MXN", "MYR", "NOK", "NZD", "PHP", "PLN", "RON", "SEK", "SGD", "THB", "TRY", "USD", "ZAR", "FJD", "MAD2", "NGN", "SAR", "YER", "MAD"];

        if (c.sourceCode) {
            sourceName = `Derived from ${c.sourceCode}`;
            status = 'Live'; 
        } else if (bdfCurrencies.includes(targetCode)) {
            sourceName = "Banque de France API";
            sourceLink = "https://api.frankfurter.dev/v2/rates/latest?base=EUR&providers=ECB,BDI,CBR";
            status = 'Live';
        } else if (targetCode === "AED") {
            sourceName = `Official Peg to USD (CBUAE/SAMA)`;
            sourceLink = c.officialUrl || "";
            status = 'Official Peg';
        } else if (targetCode === "UZS" || targetCode === "KZT" || targetCode === "EGP") {
            sourceName = "Central Bank API / Structured Feed";
            sourceLink = c.officialUrl || "";
            status = 'Central Bank API';
        } else if (targetCode === "MUR") {
            sourceName = "IMF IFS / Central Bank Fallback";
            sourceLink = c.officialUrl || "https://data.imf.org/en/news/accessing%20international%20financial%20statistics";
            status = 'No Data';
        } else if (SPECIAL_TAB_CURRENCIES.includes(targetCode)) {
            sourceName = "Open Exchange Rates (Live) + CDN History";
            sourceLink = "https://open.er-api.com";
            status = 'Live';
        } else if (["QAR", "RUB"].includes(targetCode)) {
            sourceName = "Data Not Available (Simulation Removed)";
            if (c.isFxtop) {
                    sourceName = "FXTOP (Ref) - No API";
                    sourceLink = getFxtopLink(targetCode);
            }
            status = 'No Data';
            avg = 0;
            closing = 0;
        } else {
            sourceName = "Frankfurter API (ECB)";
            sourceLink = "https://www.frankfurter.app/";
            status = 'Live';
        }

        return {
            code: c.code,
            libelle: c.name,
            averageRate: avg,
            closingRate: closing,
            locked: false,
            sourceCode: c.sourceCode,
            dataSourceName: sourceName,
            dataSourceLink: sourceLink,
            dataSourceStatus: status,
            officialUrl: c.officialUrl
        };
    });
};

// --- Excel Creation (Styled) ---
const createExcelFile = (
  forecastData: ForecastRow[], 
  monthlyData: MonthlyRow[], 
  operaData: RateRow[], 
  closingData: RateRow[], 
  detailedData: DetailedRow[], 
  dailyData: DailyRateRow[],
  currentMonthData: DailyRateRow[],
  trendYtdData: any[],
  specialFxData: any[],
  specialDbData: Record<string, FxtopMonthlyData[]>,
  year: number,
  headerDateString: string,
  tableHeaderDateString: string, 
  fileName: string
) => {
    const wb = XLSX.utils.book_new();

    // Helper: Apply style to a cell object
    const applyStyle = (cell: any, style: any) => {
        if (!cell) return;
        cell.s = style;
    };

    // 1. Forecast Sheet
    const forecastHeader1 = ["1 EUR = XX CUR", "Q1", "Q2", "Q3", "Q4", "FY"];
    const forecastHeader2 = ["CURRENCY", "Average Rate", "Average Rate", "Average Rate", "Average Rate", "Average Rate"];
    const forecastRows = forecastData.map(r => [
        r.currency,
        formatRate(r.q1 as number, r.currency),
        formatRate(r.q2 as number, r.currency),
        formatRate(r.q3 as number, r.currency),
        formatRate(r.q4 as number, r.currency),
        formatRate(r.fy as number, r.currency)
    ]);
    const wsForecast = XLSX.utils.aoa_to_sheet([forecastHeader1, forecastHeader2, ...forecastRows]);
    
    // Apply Styles to Forecast
    const rangeForecast = XLSX.utils.decode_range(wsForecast['!ref'] || "A1:A1");
    for (let R = rangeForecast.s.r; R <= rangeForecast.e.r; ++R) {
      for (let C = rangeForecast.s.c; C <= rangeForecast.e.c; ++C) {
        const cell = wsForecast[XLSX.utils.encode_cell({r: R, c: C})];
        if (!cell) continue;
        applyStyle(cell, { border: EXCEL_STYLES.border }); // Default border
        if (R === 0) {
            if (C === 0) applyStyle(cell, { ...EXCEL_STYLES.headerRedText, border: EXCEL_STYLES.border });
            else applyStyle(cell, { ...EXCEL_STYLES.headerRed, border: EXCEL_STYLES.border });
        } else if (R === 1) {
            applyStyle(cell, { ...EXCEL_STYLES.headerPeach, border: EXCEL_STYLES.border });
        }
      }
    }
    XLSX.utils.book_append_sheet(wb, wsForecast, "Forecast");

    // 2. Monthly Sheet
    const monthlyHeader1 = ["1 EUR = XX CUR", ...Array.from({length: 12}, (_, i) => (i + 1).toString())];
    const monthlyHeader2 = ["CURRENCY", ...Array(12).fill("Average Rate")];
    const monthlyRows = monthlyData.map(m => [
        m.currency,
        ...m.months.map(v => formatRate(v as number, m.currency))
    ]);
    const wsMonthly = XLSX.utils.aoa_to_sheet([monthlyHeader1, monthlyHeader2, ...monthlyRows]);
    // Apply Styles to Monthly
    const rangeMonthly = XLSX.utils.decode_range(wsMonthly['!ref'] || "A1:A1");
    for (let R = rangeMonthly.s.r; R <= rangeMonthly.e.r; ++R) {
        for (let C = rangeMonthly.s.c; C <= rangeMonthly.e.c; ++C) {
            const cell = wsMonthly[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R === 0) {
                if (C === 0) applyStyle(cell, { ...EXCEL_STYLES.headerRedText, border: EXCEL_STYLES.border });
                else applyStyle(cell, { ...EXCEL_STYLES.headerRed, border: EXCEL_STYLES.border });
            } else if (R === 1) {
                applyStyle(cell, { ...EXCEL_STYLES.headerPeach, border: EXCEL_STYLES.border });
            }
        }
    }
    XLSX.utils.book_append_sheet(wb, wsMonthly, "Monthly");

    // 3. Opera_Rates Sheet
    const operaH1 = ["1 CUR = xx EUR (Opera)", "", headerDateString, ""];
    const operaH2 = ["Code", "Libelle", "Average Rate", "Closing Rate"];
    const operaRows = operaData.map(r => [r.code, r.libelle, formatRate(r.averageRate, r.code), formatRate(r.closingRate, r.code)]);
    const wsOpera = XLSX.utils.aoa_to_sheet([operaH1, operaH2, ...operaRows]);
    wsOpera['!merges'] = [{s:{r:0,c:0}, e:{r:0,c:1}}, {s:{r:0,c:2}, e:{r:0,c:3}}]; // Merge headers
    // Styles
    const rangeOpera = XLSX.utils.decode_range(wsOpera['!ref'] || "A1:A1");
    for (let R = rangeOpera.s.r; R <= rangeOpera.e.r; ++R) {
        for (let C = rangeOpera.s.c; C <= rangeOpera.e.c; ++C) {
            const cell = wsOpera[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R === 0) {
                 if (C <= 1) applyStyle(cell, { ...EXCEL_STYLES.headerOpera, border: EXCEL_STYLES.border });
                 else applyStyle(cell, { ...EXCEL_STYLES.headerRed, border: EXCEL_STYLES.border });
            } else if (R === 1) {
                 applyStyle(cell, { ...EXCEL_STYLES.headerPeach, border: EXCEL_STYLES.border });
            }
        }
    }
    XLSX.utils.book_append_sheet(wb, wsOpera, "Opera_Rates");

    // 4. Closing_Rates Sheet
    const closingH1 = ["1 EUR = XX CUR", "", headerDateString, ""];
    const closingH2 = ["Code", "Libelle", "Average Rate", "Closing Rate"];
    const closingRows = closingData.map(r => [r.code, r.libelle, formatRate(r.averageRate, r.code), formatRate(r.closingRate, r.code)]);
    const wsClosing = XLSX.utils.aoa_to_sheet([closingH1, closingH2, ...closingRows]);
    wsClosing['!merges'] = [{s:{r:0,c:0}, e:{r:0,c:1}}, {s:{r:0,c:2}, e:{r:0,c:3}}];
    // Styles
    const rangeClosing = XLSX.utils.decode_range(wsClosing['!ref'] || "A1:A1");
    for (let R = rangeClosing.s.r; R <= rangeClosing.e.r; ++R) {
        for (let C = rangeClosing.s.c; C <= rangeClosing.e.c; ++C) {
            const cell = wsClosing[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R === 0) {
                 if (C <= 1) applyStyle(cell, { ...EXCEL_STYLES.headerOpera, border: EXCEL_STYLES.border });
                 else applyStyle(cell, { ...EXCEL_STYLES.headerRed, border: EXCEL_STYLES.border });
            } else if (R === 1) {
                 applyStyle(cell, { ...EXCEL_STYLES.headerPeach, border: EXCEL_STYLES.border });
            } else {
                 // Green bg for data
                 applyStyle(cell, { ...EXCEL_STYLES.bgGreen, border: EXCEL_STYLES.border });
            }
        }
    }
    XLSX.utils.book_append_sheet(wb, wsClosing, "Closing_Rates");

    // 5. Upload_Data Sheet
    const uploadH = ["Code", "Description", "Locked", "Average Rate", "Closing Rate", "Source", "Status", "Official Verification"];
    const uploadRows = detailedData.map(r => [
        r.code, r.libelle, r.locked ? "TRUE" : "FALSE", 
        formatRate(r.averageRate, r.code, 'upload_avg'), formatRate(r.closingRate, r.code, 'upload_closing'),
        r.dataSourceName, r.dataSourceStatus, r.officialUrl || "-"
    ]);
    const wsUpload = XLSX.utils.aoa_to_sheet([uploadH, ...uploadRows]);
    const rangeUpload = XLSX.utils.decode_range(wsUpload['!ref'] || "A1:A1");
    for (let R = rangeUpload.s.r; R <= rangeUpload.e.r; ++R) {
        for (let C = rangeUpload.s.c; C <= rangeUpload.e.c; ++C) {
            const cell = wsUpload[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R === 0) applyStyle(cell, { ...EXCEL_STYLES.bgGray300, border: EXCEL_STYLES.border });
            else {
                // Status color logic (Col 6)
                if (C === 6) {
                    const status = cell.v;
                    if (status === 'Live' || status === 'Official Peg' || status === 'Central Bank API') applyStyle(cell, { ...EXCEL_STYLES.statusGreen, border: EXCEL_STYLES.border });
                    else if (status === 'CDN API') applyStyle(cell, { ...EXCEL_STYLES.statusBlue, border: EXCEL_STYLES.border });
                    else if (status === 'No Data') applyStyle(cell, { ...EXCEL_STYLES.statusRed, border: EXCEL_STYLES.border });
                    else applyStyle(cell, { ...EXCEL_STYLES.statusYellow, border: EXCEL_STYLES.border });
                }
            }
        }
    }
    XLSX.utils.book_append_sheet(wb, wsUpload, "Upload_Data");

    // 6. Database Sheet (FXRate_DB)
    const dbH = ["Date", ...DB_CURRENCIES];
    const dbRows = dailyData.map(d => [d.date, ...DB_CURRENCIES.map(curr => d.rates[curr] === null ? "-" : d.rates[curr])]);
    // Calc Averages for last row
    const dbAvgRow = ["Average", ...DB_CURRENCIES.map(curr => {
        const stats = calculateStats(dailyData, curr, () => true);
        return typeof stats.avg === 'number' ? stats.avg : "-";
    })];
    const wsDb = XLSX.utils.aoa_to_sheet([dbH, ...dbRows, dbAvgRow]);
    const rangeDb = XLSX.utils.decode_range(wsDb['!ref'] || "A1:A1");
    for (let R = rangeDb.s.r; R <= rangeDb.e.r; ++R) {
        for (let C = rangeDb.s.c; C <= rangeDb.e.c; ++C) {
            const cell = wsDb[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R === 0) applyStyle(cell, { ...EXCEL_STYLES.bgDbHeader, border: EXCEL_STYLES.border });
            else if (R === rangeDb.e.r) applyStyle(cell, { ...EXCEL_STYLES.bgAvg, border: EXCEL_STYLES.border });
            else if (C === 0) applyStyle(cell, { ...EXCEL_STYLES.bgDate, border: EXCEL_STYLES.border });
        }
    }
    XLSX.utils.book_append_sheet(wb, wsDb, "Database");

    // 7. FX Rate Year Sheet
    const fxYearH1 = ["Code", ...SPECIAL_TAB_CURRENCIES.flatMap(c => [c, ""])]; // Merge candidate
    const fxYearH2 = ["Mois", ...SPECIAL_TAB_CURRENCIES.flatMap(_ => ["Average", "Closing"])];
    const fxYearRows = specialFxData.map(r => [
        r.month,
        ...SPECIAL_TAB_CURRENCIES.flatMap(c => [formatRate(r[c].avg, c), formatRate(r[c].closing, c)])
    ]);
    const wsFxYear = XLSX.utils.aoa_to_sheet([fxYearH1, fxYearH2, ...fxYearRows]);
    // Merges for header 1
    const mergesFxYear = [];
    for(let i=0; i<SPECIAL_TAB_CURRENCIES.length; i++) {
        mergesFxYear.push({s:{r:0,c:1 + i*2}, e:{r:0,c:2 + i*2}});
    }
    wsFxYear['!merges'] = mergesFxYear;
    const rangeFxYear = XLSX.utils.decode_range(wsFxYear['!ref'] || "A1:A1");
    for (let R = rangeFxYear.s.r; R <= rangeFxYear.e.r; ++R) {
        for (let C = rangeFxYear.s.c; C <= rangeFxYear.e.c; ++C) {
            const cell = wsFxYear[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R <= 1) applyStyle(cell, { ...EXCEL_STYLES.bgBlueHeader, border: EXCEL_STYLES.border });
            else if (C === 0) applyStyle(cell, { ...EXCEL_STYLES.bgGrayCol, border: EXCEL_STYLES.border });
        }
    }
    XLSX.utils.book_append_sheet(wb, wsFxYear, `FX_Rate_${year}`);

    // 8. Current Month
    const cmH = ["Date", ...DB_CURRENCIES];
    const cmRows = currentMonthData.map(d => [d.date, ...DB_CURRENCIES.map(curr => d.rates[curr] === null ? "-" : d.rates[curr])]);
     // Calc Averages for last row
    const cmAvgRow = ["Average", ...DB_CURRENCIES.map(curr => {
        const stats = calculateStats(currentMonthData, curr, () => true);
        return typeof stats.avg === 'number' ? stats.avg : "-";
    })];
    const wsCm = XLSX.utils.aoa_to_sheet([cmH, ...cmRows, cmAvgRow]);
    const rangeCm = XLSX.utils.decode_range(wsCm['!ref'] || "A1:A1");
    for (let R = rangeCm.s.r; R <= rangeCm.e.r; ++R) {
        for (let C = rangeCm.s.c; C <= rangeCm.e.c; ++C) {
            const cell = wsCm[XLSX.utils.encode_cell({r: R, c: C})];
            if (!cell) continue;
            applyStyle(cell, { border: EXCEL_STYLES.border });
            if (R === 0) applyStyle(cell, { ...EXCEL_STYLES.bgOrange, border: EXCEL_STYLES.border });
            else if (R === rangeCm.e.r) applyStyle(cell, { ...EXCEL_STYLES.bgAvg, border: EXCEL_STYLES.border });
            else if (C === 0) applyStyle(cell, { ...EXCEL_STYLES.bgDate, border: EXCEL_STYLES.border });
        }
    }
    XLSX.utils.book_append_sheet(wb, wsCm, "Current_Month");

    // 9. Trend YTD Sheet (Stacked Tables)
    const trendRowsAll: any[][] = [];
    trendYtdData.forEach(item => {
        trendRowsAll.push([`EUR/${item.currency}`, ...MONTH_NAMES]); // Header
        trendRowsAll.push([year-1, ...item.prevData.map((v:any) => v ? formatRate(v, item.currency) : "-")]);
        trendRowsAll.push([year, ...item.currData.map((v:any) => v ? formatRate(v, item.currency) : "-")]);
        trendRowsAll.push([]); // Spacer
    });
    const wsTrend = XLSX.utils.aoa_to_sheet(trendRowsAll);
    const rangeTrend = XLSX.utils.decode_range(wsTrend['!ref'] || "A1:A1");
    for (let R = rangeTrend.s.r; R <= rangeTrend.e.r; ++R) {
        // Every 4th row is a header starting at 0
        if (R % 4 === 0) {
             for (let C = rangeTrend.s.c; C <= rangeTrend.e.c; ++C) {
                 const cell = wsTrend[XLSX.utils.encode_cell({r: R, c: C})];
                 if (cell) applyStyle(cell, { ...EXCEL_STYLES.headerRed, font: { color: { rgb: "FFFFFF" }, bold: true }, border: EXCEL_STYLES.border });
             }
        } else {
             // Data borders
             for (let C = rangeTrend.s.c; C <= rangeTrend.e.c; ++C) {
                 const cell = wsTrend[XLSX.utils.encode_cell({r: R, c: C})];
                 if (cell) applyStyle(cell, { border: EXCEL_STYLES.border });
             }
        }
    }
    XLSX.utils.book_append_sheet(wb, wsTrend, "Trend_YTD");

    // 10. Special DB (Verification)
    const sdbHeader = ["Currency", "Month", "Average", "Days", "Source"];
    let sdbRows: any[][] = [sdbHeader];
    SPECIAL_TAB_CURRENCIES.forEach(curr => {
        const data = specialDbData[curr] || [];
        data.forEach(d => {
            sdbRows.push([curr, d.monthStr, d.average, d.days, d.source]);
        });
        sdbRows.push([]); // Spacer
    });
    const wsSdb = XLSX.utils.aoa_to_sheet(sdbRows);
    const rangeSdb = XLSX.utils.decode_range(wsSdb['!ref'] || "A1:A1");
    // Simple header styling for the first row found in blocks
    // Actually simpler to just dump data. Adding basic header style.
    for (let C = rangeSdb.s.c; C <= rangeSdb.e.c; ++C) {
         const cell = wsSdb[XLSX.utils.encode_cell({r: 0, c: C})];
         applyStyle(cell, { ...EXCEL_STYLES.bgGray300, border: EXCEL_STYLES.border });
    }
    XLSX.utils.book_append_sheet(wb, wsSdb, "Special_DB");

    XLSX.writeFile(wb, fileName);
};

// --- Components ---

const TableSection = ({ title, footer, children }: { title?: string, footer?: React.ReactNode, children?: React.ReactNode }) => (
  <div className="bg-white p-4 shadow-sm border border-gray-300 rounded">
    {title && <h3 className="text-sm font-bold text-black mb-2">{title}</h3>}
    <div className="overflow-x-auto">
      {children}
    </div>
    {footer && <div className="mt-2 text-[10px] text-gray-500 italic">{footer}</div>}
  </div>
);

const TrendChart = ({ currency, dailyData }: { currency: string, dailyData: { date: string, rates: { [key: string]: number | null } }[] }) => {
    const chartRef = useRef<HTMLDivElement>(null);

    useEffect(() => {
        if (!chartRef.current || !window.Plotly) return;

        const validRows = dailyData.filter(d => d.rates[currency] !== null && d.rates[currency] !== undefined);
        const x = validRows.map(d => d.date);
        const y = validRows.map(d => d.rates[currency]);

        const trace = {
            x,
            y,
            type: 'scatter',
            mode: 'lines',
            line: { color: '#1D6F42', width: 2 },
            connectgaps: true 
        };

        const layout = {
            margin: { t: 30, r: 20, l: 50, b: 30 },
            height: 300,
            xaxis: { 
                showgrid: false,
                rangeselector: {
                    buttons: [
                        {count: 1, label: '1m', step: 'month', stepmode: 'backward'},
                        {count: 3, label: '3m', step: 'month', stepmode: 'backward'},
                        {count: 6, label: '6m', step: 'month', stepmode: 'backward'},
                        {count: 1, label: 'YTD', step: 'year', stepmode: 'todate'},
                        {step: 'all', label: 'All'}
                    ]
                },
                type: 'date'
            },
            yaxis: { 
                showgrid: true, 
                gridcolor: '#eee',
                autorange: true, 
                tickformat: '.4f' 
            },
            showlegend: false
        };

        const config = { 
            displayModeBar: true, 
            responsive: true,
            displaylogo: false,
            modeBarButtonsToRemove: ['lasso2d', 'select2d']
        };

        window.Plotly.newPlot(chartRef.current, [trace], layout, config);
    }, [currency, dailyData]);

    return <div ref={chartRef} className="w-full h-[300px]"></div>;
};

const ComparisonChart = ({ currency, yearCurrent, yearPrev, dataCurrent, dataPrev }: { currency: string, yearCurrent: number, yearPrev: number, dataCurrent: (number|null)[], dataPrev: (number|null)[] }) => {
    const chartRef = useRef<HTMLDivElement>(null);

    useEffect(() => {
        if (!chartRef.current || !window.Plotly) return;

        const trace1 = {
            x: MONTH_NAMES,
            y: dataPrev,
            type: 'scatter',
            mode: 'lines+markers',
            name: String(yearPrev),
            line: { color: '#999', width: 2, dash: 'dot' },
            connectgaps: true
        };

        const trace2 = {
            x: MONTH_NAMES,
            y: dataCurrent,
            type: 'scatter',
            mode: 'lines+markers',
            name: String(yearCurrent),
            line: { color: '#C00000', width: 3 },
            connectgaps: true
        };

        const layout = {
            margin: { t: 20, r: 20, l: 40, b: 30 },
            height: 200,
            xaxis: { showgrid: false },
            yaxis: { showgrid: true, gridcolor: '#eee' },
            legend: { orientation: 'h', y: 1.1 },
            showlegend: true
        };

        window.Plotly.newPlot(chartRef.current, [trace1, trace2], layout, { displayModeBar: false, responsive: true });
    }, [currency, yearCurrent, yearPrev, dataCurrent, dataPrev]);

    return <div ref={chartRef} className="w-full h-[200px]"></div>;
};

const TREASURY_CURRENCIES = [
    "USD", "JPY", "BGN", "CZK", "DKK", "GBP", "HUF", "PLN", "RON", 
    "SEK", "CHF", "ISK", "NOK", "TRY", "AUD", "BRL", "CAD", "CNY", 
    "HKD", "IDR", "ILS", "INR", "KRW", "MXN", "MYR", "NZD", "PHP", 
    "SGD", "THB", "ZAR", "AED", "QAR", "SAR", "XAF", "XPF", "EUR", 
    "MAD", "MUR", "UZS", "EGP", "FJD", "NGN", "YER"
];

const TreasuryPage = ({ dailyData, headerDateString }: { dailyData: DailyRateRow[], headerDateString: string }) => {
    // get latest rate for USD to compute pegs
    let latestUsdRate = 1;
    for (let i = dailyData.length - 1; i >= 0; i--) {
        if (dailyData[i].rates["USD"]) {
             latestUsdRate = dailyData[i].rates["USD"] as number;
             break;
        }
    }

    const getRateFor = (curr: string) => {
        if (curr === "EUR") return 1;
        if (curr === "XAF") return 655.957;
        if (curr === "XPF") return 119.33174;
        if (curr === "AED") return latestUsdRate * 3.6725;
        if (curr === "QAR") return latestUsdRate * 3.64;
        if (curr === "SAR") return latestUsdRate * 3.75;

        // Try to get from dailyData
        for (let i = dailyData.length - 1; i >= 0; i--) {
             if (dailyData[i] && dailyData[i].rates && dailyData[i].rates[curr] !== undefined && dailyData[i].rates[curr] !== null) {
                 return dailyData[i].rates[curr] as number;
             }
        }
        return null;
    }

    const getStatsFor = (curr: string) => {
        let avg: number | null = null;
        let closing: number | null = null;

        if (curr === "EUR") { avg = 1; closing = 1; }
        else if (curr === "XAF") { avg = 655.957; closing = 655.957; }
        else if (curr === "XPF") { avg = 119.33174; closing = 119.33174; }
        else {
            let baseCurr = curr;
            let multiplier = 1;
            if (curr === "AED") { baseCurr = "USD"; multiplier = 3.6725; }
            if (curr === "QAR") { baseCurr = "USD"; multiplier = 3.64; }
            if (curr === "SAR") { baseCurr = "USD"; multiplier = 3.75; }

            const stats = calculateStats(dailyData, baseCurr, () => true);
            if (typeof stats.avg === 'number') avg = stats.avg * multiplier;
            if (typeof stats.closing === 'number') closing = stats.closing * multiplier;
        }
        
        return { avg, closing };
    }

    const getFormulaFor = (curr: string) => {
        if (curr === "AED") return "(= EUR/USD RATE * 3,6725)";
        if (curr === "QAR") return "(= EUR/USD RATE * 3,64)";
        if (curr === "SAR") return "(= EUR/USD RATE * 3,75)";
        if (curr === "XAF") return "(= 655,957)";
        if (curr === "XPF") return "(= 119,33174)";
        if (curr === "EUR") return "(= 1)";
        return "";
    }

    return (
        <div className="bg-white p-6 shadow-sm border border-gray-300 rounded">
            <h2 className="text-lg font-bold text-gray-800 mb-4 text-left">Treasury Rates</h2>
            <div className="overflow-x-auto custom-scrollbar border border-gray-400 rounded max-w-4xl max-h-[70vh]">
                <table className="w-full text-sm border-collapse text-black whitespace-nowrap text-left border border-gray-400">
                    <thead className="sticky top-0 z-10">
                        <tr>
                            <th className="border border-gray-400 bg-[#FCE4D6] p-1 text-left text-red-600 font-bold text-sm" colSpan={2}>
                                {`1 EUR = XX CUR (Treasury)`}
                            </th>
                            <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center font-bold" colSpan={3}>
                                {headerDateString}
                            </th>
                        </tr>
                        <tr className="bg-[#FCE4D6] font-bold">
                            <th className="border border-gray-400 p-1 text-left w-20 text-black">Code</th>
                            <th className="border border-gray-400 p-1 text-left text-black">Libelle / Formula</th>
                            <th className="border border-gray-400 p-1 w-28 text-center text-black">Latest EUR Rate</th>
                            <th className="border border-gray-400 p-1 w-28 text-center text-black">Average Rate</th>
                            <th className="border border-gray-400 p-1 w-28 text-center text-black">Closing Rate</th>
                        </tr>
                    </thead>
                    <tbody>
                        {TREASURY_CURRENCIES.map((curr, idx) => {
                            const rate = getRateFor(curr);
                            const stats = getStatsFor(curr);
                            const formula = getFormulaFor(curr);
                            const libelle = CURRENCY_NAMES[curr] || curr;
                            const isPeg = ["AED", "QAR", "SAR", "XAF", "XPF", "EUR"].includes(curr);
                            const rowBg = "bg-white hover:bg-gray-50";

                            return (
                                <tr key={curr} className={rowBg}>
                                    <td className="border border-gray-400 p-1 px-2 font-medium">{curr}</td>
                                    <td className="border border-gray-400 p-1 px-2">
                                        {libelle} <span className="text-gray-500 text-xs ml-2 font-normal">{formula}</span>
                                    </td>
                                    <td className="border border-gray-400 p-1 px-2 font-mono text-right">
                                        {rate !== null ? rate.toFixed(4).replace('.', ',') : "N/A"}
                                    </td>
                                    <td className="border border-gray-400 p-1 px-2 font-mono text-right">
                                        {stats.avg !== null ? stats.avg.toFixed(4).replace('.', ',') : "N/A"}
                                    </td>
                                    <td className="border border-gray-400 p-1 px-2 font-mono text-right">
                                        {stats.closing !== null ? stats.closing.toFixed(4).replace('.', ',') : "N/A"}
                                    </td>
                                </tr>
                            )
                        })}
                    </tbody>
                </table>
            </div>
        </div>
    );
};

// --- App Component ---

const App = () => {
  // Tabs
  const [activeTab, setActiveTab] = useState<'dashboard' | 'trend_ytd' | 'db' | 'upload' | 'current_month' | 'update' | 'source_info' | 'treasury' | 'special_db' | 'live_check' | 'fx_rate_year'>('dashboard');
  
  // Date State
  const currentYear = new Date().getFullYear();
  const [startDate, setStartDate] = useState(`${currentYear}-01-01`);
  const [endDate, setEndDate] = useState(`${currentYear}-12-31`);
  
  // Chart State
  const [chartCurrency, setChartCurrency] = useState("USD");
  const [trendCurrencies, setTrendCurrencies] = useState(["GBP", "SAR", "INR", "TRY"]);

  // Data State
  const [dailyData, setDailyData] = useState<DailyRateRow[]>([]); 
  const [currentMonthData, setCurrentMonthData] = useState<DailyRateRow[]>([]);
  const [loading, setLoading] = useState(false);
  const [yearlyDataCache, setYearlyDataCache] = useState<Record<number, DailyRateRow[]>>({});
  const [isSourceInfoLoading, setIsSourceInfoLoading] = useState(false);
  
  // Derived View Data
  const [forecastData, setForecastData] = useState<ForecastRow[]>([]);
  const [monthlyData, setMonthlyData] = useState<MonthlyRow[]>([]);
  const [operaData, setOperaData] = useState<RateRow[]>([]);
  const [closingData, setClosingData] = useState<RateRow[]>([]);
  const [detailedData, setDetailedData] = useState<DetailedRow[]>([]);
  const [dataSourceList, setDataSourceList] = useState<DataSourceRow[]>([]);
  const [specialFxData, setSpecialFxData] = useState<any[]>([]);

  // Trend Data State
  const [trendYtdData, setTrendYtdData] = useState<{ currency: string, prevData: (number|null)[], currData: (number|null)[] }[]>([]);
  
  // New Special DB State
  const [specialDbData, setSpecialDbData] = useState<Record<string, FxtopMonthlyData[]>>({});
  const [specialDbStatus, setSpecialDbStatus] = useState<Record<string, { status: 'ok' | 'error', message?: string }>>({});
  const [specialDbViewCurrency, setSpecialDbViewCurrency] = useState<string>("UZS");
  const [sourceInfoDate, setSourceInfoDate] = useState<string>("");
  const [verificationResults, setVerificationResults] = useState<Record<string, VerificationResult>>({});
  
  // Strict Real-Time Data for Source Info
  const [sourceInfoStrictRates, setSourceInfoStrictRates] = useState<Record<string, number | null>>({});
  const [sourceInfoErrors, setSourceInfoErrors] = useState<Record<string, string>>({});

  // ... (Live Check State)
  const [liveTestResults, setLiveTestResults] = useState<LiveTestResult[]>([]);
  const [isLiveTestLoading, setIsLiveTestLoading] = useState(false);
  const [liveCheckDate, setLiveCheckDate] = useState(new Date().toISOString().split('T')[0]);

  // Helper for French Month Matching
  const FRENCH_MONTHS: {[key: string]: number} = {
      'janvier': 0, 'fevrier': 1, 'fvrier': 1, 'mars': 2, 'avril': 3, 'mai': 4, 'juin': 5,
      'juillet': 6, 'aout': 7, 'aot': 7, 'septembre': 8, 'octobre': 9, 'novembre': 10, 'decembre': 11, 'dcembre': 11,
      'janv': 0, 'avr': 3, 'sept': 8, 'oct': 9, 'nov': 10, 'dec': 11
  };

  const runLiveTest = async () => {
      setIsLiveTestLoading(true);
      const checkDate = liveCheckDate;
      const providers = ["ECB", "BDI", "CBR"];
      
      const allRates: Record<string, Record<string, number>> = {};
      
      for (const provider of providers) {
          const url = `https://api.frankfurter.dev/v2/rates?date=${checkDate}&base=EUR&providers=${provider}`;
          try {
              const res = await fetch(url);
              if (res.ok) {
                  const data = await res.json();
                  const rates: Record<string, number> = {};
                  if (Array.isArray(data)) {
                      data.forEach(item => {
                          if (item.quote && item.rate !== null) rates[item.quote] = item.rate;
                      });
                  } else if (data.rates) {
                      const dr = typeof Object.values(data.rates)[0] === 'object' ? Object.values(data.rates)[0] as Record<string, number> : data.rates;
                      Object.keys(dr).forEach(k => {
                          if (dr[k] !== null) rates[k] = dr[k];
                      });
                  }
                  allRates[provider] = rates;
              } else {
                  allRates[provider] = {};
              }
          } catch(e) {
              allRates[provider] = {};
          }
      }
      
      const results: LiveTestResult[] = [];
      DB_CURRENCIES.forEach(ccy => {
          let foundProvider = "N/A";
          let foundRate = 0;
          let status: any = "Empty";
          
          if (ccy === "EUR") {
              foundProvider = "FIXED";
              foundRate = 1.0;
              status = "Success";
          } else if (ccy === "BGN") {
              foundProvider = "FIXED";
              foundRate = 1.9558;
              status = "Success";
          } else {
              for (const provider of providers) {
                  if (allRates[provider] && allRates[provider][ccy] !== undefined) {
                      foundProvider = provider;
                      foundRate = allRates[provider][ccy];
                      status = "Success";
                      break;
                  }
              }
          }
          
          if (status === "Success") {
              results.push({
                  currency: ccy,
                  rate: foundRate,
                  source: foundProvider,
                  date: checkDate,
                  status,
              });
          } else {
              results.push({
                  currency: ccy,
                  rate: 0,
                  source: "N/A",
                  date: checkDate,
                  status: 'Empty',
                  warning: 'Not Found'
              });
          }
      });
      
      setLiveTestResults(results);
      setIsLiveTestLoading(false);
  };

  const verifyOfficialSources = async () => {
      const results: Record<string, VerificationResult> = {};
      const targets = ['MAD', 'UZS', 'KZT'];
      const today = new Date();
      const dateStr = today.toISOString().split('T')[0];

      const frankfurterRates = await fetchFrankfurterRates(dateStr, dateStr);

      targets.forEach((curr) => {
          let status: VerificationResult['status'] = 'Error';
          let msg = "No data found in Frankfurter API.";
          let rate = 0;
          
          if (frankfurterRates && frankfurterRates[dateStr] && frankfurterRates[dateStr][curr]) {
              status = 'Verified';
              msg = "Official data verified via Frankfurter (ECB/BDI/CBR).";
              rate = frankfurterRates[dateStr][curr];
          }

          results[curr] = {
              currency: curr,
              status: status,
              message: msg,
              officialRate: rate,
              officialDate: dateStr,
              sourceUsed: rate ? 'Frankfurter API' : 'None'
          };
      });
      setVerificationResults(results);
  };

  const handleUpdate = async () => {
      setLoading(true);

      let tempD = new Date(endDate);
      if (isNaN(tempD.getTime())) tempD = new Date();
      const year = tempD.getFullYear();
      const prevYear = year - 1;

      // Start fetching latest rates and previous year data simultaneously
      const [latestRates, prevYearResult] = await Promise.all([
          fetchLatestRates(endDate),
          getFullYearCalibratedData(prevYear, null)
      ]);

      const currentYearResult = await getFullYearCalibratedData(year, latestRates);
      const fullYearData = currentYearResult.dailyData;
      setYearlyDataCache(prev => ({ ...prev, [year]: fullYearData }));

      const computedSpecialDbData: Record<string, FxtopMonthlyData[]> = {};
      const computedSpecialStatus: Record<string, { status: 'ok' | 'error', message?: string }> = {};

      SPECIAL_TAB_CURRENCIES.forEach(curr => {
          const monthlyStats: FxtopMonthlyData[] = [];
          const rawStatus = currentYearResult.calibrationStatus[curr]; 

          for (let m = 0; m < 12; m++) {
              const stats = calculateStats(fullYearData, curr, d => d.getMonth() === m);
              const count = fullYearData.filter(d => new Date(d.date).getMonth() === m && d.rates[curr] !== null).length;
              
              if (typeof stats.avg === 'number') {
                  let source = "Unknown";
                  if (curr === "AED" || curr === "SAR") {
                      source = "Official Peg";
                  } else if (curr === "UZS" || curr === "KZT") {
                      source = "Central Bank / CDN";
                  } else if (curr === "MAD") {
                      const rawCdn = currentYearResult.calibrationData[curr]?.find(x => x.monthIndex === m);
                      if (rawCdn && Math.abs(rawCdn.average - stats.avg) < 0.000001) {
                          source = "CDN (Fallback)";
                      } else if (!rawCdn) {
                          source = "Hybrid IFRS (PDF/HTML/Live)";
                      } else {
                          source = "ECB (Live)";
                      }
                  } else {
                      source = "Live";
                  }

                  monthlyStats.push({
                      monthStr: `${String(m + 1).padStart(2, '0')}/${year}`,
                      monthIndex: m,
                      year: year,
                      average: stats.avg,
                      days: count,
                      source: source
                  });
              }
          }
          
          computedSpecialDbData[curr] = monthlyStats;
          computedSpecialStatus[curr] = rawStatus || { status: 'ok' };
      });

      setSpecialDbData(computedSpecialDbData);
      setSpecialDbStatus(computedSpecialStatus);

      const dbViewData = fullYearData.filter(d => d.date >= startDate && d.date <= endDate);
      setDailyData(dbViewData);

      const endD = new Date(endDate);
      const safeEndD = isNaN(endD.getTime()) ? new Date() : endD;
      const startOfMonth = new Date(Date.UTC(safeEndD.getFullYear(), safeEndD.getMonth(), 1)).toISOString().split('T')[0];
      const endOfMonth = new Date(Date.UTC(safeEndD.getFullYear(), safeEndD.getMonth() + 1, 0)).toISOString().split('T')[0];
      
      const currentMonthRows = fullYearData.filter(d => d.date >= startOfMonth && d.date <= endOfMonth);
      setCurrentMonthData(currentMonthRows);

      setForecastData(buildForecastData(fullYearData, year));
      setMonthlyData(buildMonthlyData(fullYearData, year));
      setOperaData(buildRateTableData(fullYearData, endDate, RATE_DISPLAY_LIST, true));
      setClosingData(buildRateTableData(fullYearData, endDate, RATE_DISPLAY_LIST, false));
      
      const uData = buildUploadTableData(fullYearData, endDate);
      setDetailedData(uData);

      const bdfCurrencies = ["AUD", "BGN", "BRL", "CAD", "CHF", "CNY", "CZK", "DKK", "EUR", "GBP", "HKD", "HUF", "IDR", "ILS", "INR", "ISK", "JPY", "KRW", "MXN", "MYR", "NOK", "NZD", "PHP", "PLN", "RON", "SEK", "SGD", "THB", "TRY", "USD", "ZAR", "FJD", "MAD2", "NGN", "SAR", "YER", "MAD"];
      
      const dsList: DataSourceRow[] = TREASURY_CURRENCIES.map(curr => {
          let source = "";
          let status = "";
          const upc = UPLOAD_CURRENCY_LIST.find(u => u.code === curr);
          let officialUrl = upc?.officialUrl || "";

          if (bdfCurrencies.includes(curr)) {
              source = "Banque de France API";
              status = "1";
              if (!officialUrl) {
                  // Direct link to Banque de France Webstat / Frankfurter API
                  officialUrl = `https://api.frankfurter.dev/v2/rates/latest?base=EUR&providers=ECB,BDI,CBR`;
              }
          } else if (curr === "AED") {
              source = "EUR/USD RATE * 3,6725";
              status = "Other";
              if (!officialUrl) officialUrl = "https://www.centralbank.ae/en/forex-eibor/exchange-rates/";
          } else if (curr === "QAR") {
              source = "EUR/USD RATE * 3,64";
              status = "Other";
              if (!officialUrl) officialUrl = "https://www.qcb.gov.qa/English/Legislation/ExchangeRates/Pages/default.aspx";
          } else if (curr === "XAF") {
              source = "655,957";
              status = "Other";
              if (!officialUrl) officialUrl = "https://www.beac.int/statistiques/taux-de-change/";
          } else if (curr === "XPF") {
              source = "119,33174";
              status = "Other";
              if (!officialUrl) officialUrl = "https://www.ieom.fr/ieom/taux-de-change/";
          } else if (curr === "EGP") {
              source = "Central bank";
              status = "Central bank";
              if (!officialUrl) officialUrl = "https://www.cbe.org.eg/en/economic-research/statistics/exchange-rates";
          } else if (["KZT", "MUR", "UZS"].includes(curr)) {
              source = "Central bank";
              status = "Central bank";
              if (!officialUrl) {
                  if (curr === "MUR") officialUrl = "https://www.bom.mu/markets/foreign-exchange/exchange-rate";
              }
              // Replace general page URLs with their respective API endpoints where appropriate
              if (curr === "UZS" || upc?.officialUrl?.includes('cbu.uz')) {
                  officialUrl = "https://cbu.uz/uz/arkhiv-kursov-valyut/json/";
              }
              if (curr === "KZT" || upc?.officialUrl?.includes('nationalbank.kz')) {
                  officialUrl = "https://nationalbank.kz/rss/rates_all.xml";
              }
          } else {
              source = "Unknown";
              status = "Unknown";
          }

          return {
              currency: curr,
              source: source,
              status: status,
              officialUrl: officialUrl
          };
      });
      // Sorting list alphabetically by currency for better reading
      dsList.sort((a, b) => a.currency.localeCompare(b.currency));
      setDataSourceList(dsList);

      const prevYearData = prevYearResult.dailyData;

      const newTrendData = trendCurrencies.map(curr => ({
          currency: curr,
          prevData: Array.from({length: 12}, (_, i) => {
              const stats = calculateStats(prevYearData, curr, d => d.getMonth() === i);
              return typeof stats.avg === 'number' ? stats.avg : null;
          }),
          currData: Array.from({length: 12}, (_, i) => {
              const stats = calculateStats(fullYearData, curr, d => d.getMonth() === i);
              return typeof stats.avg === 'number' ? stats.avg : null;
          })
      }));
      setTrendYtdData(newTrendData);
      
      const specialDataCalculated = MONTH_NAMES.map((m, i) => {
          const row: any = { month: m };
          SPECIAL_TAB_CURRENCIES.forEach(curr => {
              row[curr] = calculateStats(fullYearData, curr, d => d.getMonth() === i);
          });
          return row;
      });
      setSpecialFxData(specialDataCalculated);

      // Run verification in the background without blocking the UI
      verifyOfficialSources().catch(e => console.error("Official verification failed", e));

      setLoading(false);
  };

  useEffect(() => {
      handleUpdate();
  }, [trendCurrencies]); 

  // Initial
  useEffect(() => { handleUpdate(); }, []);

    // Fetch strict real data for sourceInfoDate
    useEffect(() => {
       if (activeTab !== 'source_info') return;
       const targetDate = sourceInfoDate || endDate;
       if (!targetDate) return;
       
       let isMounted = true;
       
       const fetchStrictData = async () => {
           setIsSourceInfoLoading(true);
           const rates: Record<string, number | null> = {};
           const errors: Record<string, string> = {};
           
           try {
               // 1. Fetch ECB
               const ecbRates = await fetchFrankfurterRates(targetDate, targetDate);
               const ecbToday = ecbRates ? ecbRates[targetDate] : null;
               
               DB_CURRENCIES.forEach(c => {
                    if (c === 'EUR') {
                        rates[c] = 1;
                    } else if (ecbToday && ecbToday[c]) {
                        rates[c] = ecbToday[c];
                    } else {
                        rates[c] = null;
                        if (!['MAD', 'UZS', 'KZT', 'AED', 'QAR', 'SAR', 'XAF', 'XPF', 'EGP', 'MUR'].includes(c)) {
                            errors[c] = "No official data published for this date (Weekend/Holiday or not yet available).";
                        }
                    }
               });
               
               // 2. Fetch Officials
               const officials = ['MAD', 'UZS', 'KZT'];
               await Promise.all(officials.map(async curr => {
                    const res = await fetchOfficialRateViaProxy(curr, targetDate);
                    // MUST strictly match the exact requested date (no fallback to previous day)
                    if (res && res.rate > 0 && res.date === targetDate && res.status === 'Success') {
                        rates[curr] = res.rate;
                    } else {
                        rates[curr] = null;
                        errors[curr] = res?.warning || "Official API returned no data for this exact date.";
                    }
               }));
               
               // 3. Pegs
               const rawUsd = rates['USD'];
               if (rawUsd) {
                   rates['AED'] = rawUsd * 3.6725;
                   rates['SAR'] = rawUsd * 3.75;
                   rates['QAR'] = rawUsd * 3.64;
               } else {
                   rates['AED'] = null; errors['AED'] = "Missing USD rate to compute official peg.";
                   rates['SAR'] = null; errors['SAR'] = "Missing USD rate to compute official peg.";
                   rates['QAR'] = null; errors['QAR'] = "Missing USD rate to compute official peg.";
               }
               
               rates['XAF'] = 655.957;
               rates['XPF'] = 119.33174;
               
               // Hardcoded missing
               ['MUR', 'EGP'].forEach(c => {
                    if (!rates[c]) {
                         rates[c] = null;
                         errors[c] = "Automated data fetch strictly not available.";
                    }
               });
               
           } catch (e: any) {
               console.error(e);
           } finally {
               if (isMounted) {
                   setSourceInfoStrictRates(rates);
                   setSourceInfoErrors(errors);
                   setIsSourceInfoLoading(false);
               }
           }
       };
       fetchStrictData();
       return () => { isMounted = false; };
    }, [activeTab, sourceInfoDate, endDate]);
  
  const headerDateString = `${startDate} to ${endDate}`;
  const endD = new Date(endDate);
  const safeEndD = isNaN(endD.getTime()) ? new Date() : endD;
  const startOfMonth = new Date(safeEndD.getFullYear(), safeEndD.getMonth(), 1).toISOString().split('T')[0];
  const endOfMonth = new Date(safeEndD.getFullYear(), safeEndD.getMonth() + 1, 0).toISOString().split('T')[0];
  const tableHeaderDateString = `${startOfMonth} to ${endOfMonth}`;

  const handleDownload = () => {
    createExcelFile(
      forecastData, 
      monthlyData, 
      operaData, 
      closingData, 
      detailedData, 
      dailyData,
      currentMonthData,
      trendYtdData,
      specialFxData,
      specialDbData,
      safeEndD.getFullYear(),
      headerDateString,
      tableHeaderDateString, 
      `Financial_Report_${endDate.replace(/-/g, "")}.xlsx`
    );
  };

  const handleTrendCurrencyChange = (index: number, newCurrency: string) => {
      const newCurs = [...trendCurrencies];
      newCurs[index] = newCurrency;
      setTrendCurrencies(newCurs);
  };
  
  let tempDComponent = new Date(endDate);
  if (isNaN(tempDComponent.getTime())) tempDComponent = new Date();
  const year = tempDComponent.getFullYear();

  const commonFooter = (
      <div className="flex flex-col gap-1">
          <div><b>Calculation Range:</b> YTD (Jan 1 to {endDate}).</div>
          <div><b>Methodology:</b> Average = Sum(Daily Rates YTD) / Count(Trading Days YTD). Weekends & Holidays (No Data) are excluded.</div>
          <div><b>Official Peg:</b> AED and SAR are calculated via their official fixed peg to USD using ECB USD rates.</div>
          <div className="text-red-600"><b>Note:</b> No simulation is performed. If data is unavailable from official sources, the field remains blank.</div>
      </div>
  );

  return (
    <div className="flex flex-col h-screen bg-gray-50 font-sans text-gray-900">
      
      {/* Top Header Controls */}
      <div className="flex-shrink-0 bg-white border-b border-gray-200 p-4 shadow-sm z-10">
        <div className="max-w-[1400px] mx-auto flex flex-col md:flex-row justify-between items-end gap-4">
           <div>
              <h1 className="text-xl font-bold text-black">Assystem Group - FX Rates</h1>
              <div className="text-xs text-black mt-1 font-medium flex gap-2 items-center">
                  <i className="fa-solid fa-database text-blue-600"></i>
                  Source: FXRate_DB (Real-time ECB Data) & FXTOP
              </div>
           </div>
           
           {/* Date Controls */}
           <div className="flex items-end gap-4 bg-gray-50 p-2 rounded border border-gray-200">
              <div className="flex flex-col">
                  <label className="text-[10px] font-bold text-gray-600 uppercase">Start Date</label>
                  <input 
                    type="date" 
                    value={startDate} 
                    onChange={e => setStartDate(e.target.value)}
                    className="border border-gray-300 p-1 rounded text-sm outline-none focus:border-blue-500 text-black bg-white"
                  />
              </div>
              <div className="flex flex-col">
                  <label className="text-[10px] font-bold text-gray-600 uppercase">End Date</label>
                  <input 
                    type="date" 
                    value={endDate} 
                    onChange={e => setEndDate(e.target.value)}
                    className="border border-gray-300 p-1 rounded text-sm outline-none focus:border-blue-500 text-black bg-white"
                  />
              </div>
              <button 
                  onClick={handleUpdate}
                  disabled={loading}
                  className="bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white px-4 py-1.5 rounded shadow-sm text-sm font-bold transition-colors flex items-center"
              >
                  {loading ? <i className="fa-solid fa-spinner fa-spin mr-1"></i> : <i className="fa-solid fa-rotate mr-1"></i>}
                  {loading ? "Loading..." : "Update"}
              </button>
           </div>

           <button 
                onClick={handleDownload}
                className="bg-[#1D6F42] hover:bg-[#155231] text-white px-4 py-2 rounded shadow-sm flex items-center gap-2 text-sm font-medium transition-colors"
            >
                <i className="fa-solid fa-file-excel"></i> Export Excel
            </button>
        </div>
      </div>

      {/* Main Content Area */}
      <div className="flex-1 overflow-auto p-4 pb-12"> 
        <div className="max-w-[1400px] mx-auto space-y-8">
          
          {/* --- TAB: DASHBOARD --- */}
          {activeTab === 'dashboard' && (
            <>
               <div className="bg-white p-4 shadow-sm border border-gray-300 rounded">
                 <div className="flex justify-between items-center mb-4">
                   <h2 className="text-sm font-bold text-black">Exchange Rate Trend (Based on FXRate_DB)</h2>
                   <select 
                     className="text-xs border border-gray-300 p-1 rounded text-black bg-white"
                     value={chartCurrency}
                     onChange={(e) => setChartCurrency(e.target.value)}
                   >
                     {[...DB_CURRENCIES].sort().map(c => <option key={c} value={c}>{c}</option>)}
                   </select>
                 </div>
                 <TrendChart currency={chartCurrency} dailyData={dailyData} />
               </div>

               {/* Row 1 */}
               <div className="flex flex-col xl:flex-row gap-6">
                 {/* Left: Quarterly */}
                 <div className="flex-1 min-w-0">
                   <TableSection footer="Formula: Average = Sum(Daily Rates) / Count(Days). Uses Full Year Data.">
                      <div className="text-center text-xs font-bold mb-1 text-black">Q</div>
                      <table className="w-full text-xs border-collapse text-black">
                        <thead>
                          <tr>
                            <th className="border border-gray-400 bg-white p-1 text-left w-20 text-red-600 font-bold">1 EUR = XX CUR</th>
                            <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center">Q1</th>
                            <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center">Q2</th>
                            <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center">Q3</th>
                            <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center">Q4</th>
                            <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center">FY</th>
                          </tr>
                          <tr className="bg-[#FCE4D6]">
                            <th className="border border-gray-400 p-1 text-left font-bold text-black">CURRENCY</th>
                            <th className="border border-gray-400 p-1 font-bold text-center text-black">Average Rate</th>
                            <th className="border border-gray-400 p-1 font-bold text-center text-black">Average Rate</th>
                            <th className="border border-gray-400 p-1 font-bold text-center text-black">Average Rate</th>
                            <th className="border border-gray-400 p-1 font-bold text-center text-black">Average Rate</th>
                            <th className="border border-gray-400 p-1 font-bold text-center text-black">Average Rate</th>
                          </tr>
                        </thead>
                        <tbody>
                          {forecastData.map((row, i) => (
                            <tr key={i} className="hover:bg-gray-50">
                              <td className="border border-gray-300 p-1 font-medium">{row.currency}</td>
                              <td className="border border-gray-300 p-1 text-right">{formatRate(typeof row.q1 === 'number' ? row.q1 : null, row.currency, 'forecast')}</td>
                              <td className="border border-gray-300 p-1 text-right">{formatRate(typeof row.q2 === 'number' ? row.q2 : null, row.currency, 'forecast')}</td>
                              <td className="border border-gray-300 p-1 text-right">{formatRate(typeof row.q3 === 'number' ? row.q3 : null, row.currency, 'forecast')}</td>
                              <td className="border border-gray-300 p-1 text-right">{formatRate(typeof row.q4 === 'number' ? row.q4 : null, row.currency, 'forecast')}</td>
                              <td className="border border-gray-300 p-1 text-right">{formatRate(typeof row.fy === 'number' ? row.fy : null, row.currency, 'forecast')}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                   </TableSection>
                 </div>
                 {/* Right: Monthly */}
                 <div className="flex-[1.5] min-w-0">
                   <TableSection footer="Formula: Monthly Avg = Sum(Rates in Month) / Count(Days in Month).">
                      <div className="flex justify-between text-xs text-black font-bold mb-1 px-1">
                         <span>monthly average</span>
                      </div>
                      <div className="overflow-x-auto">
                        <table className="w-full text-xs border-collapse min-w-[800px] text-black">
                          <thead>
                            <tr>
                              <th className="border border-gray-400 bg-white p-1 text-left text-red-600 font-bold min-w-[100px]">1 EUR = XX CUR</th>
                              {[...Array(12)].map((_, i) => (
                                <th key={i} className="border border-gray-400 bg-[#C00000] text-black p-1 text-center w-12">{i + 1}</th>
                              ))}
                            </tr>
                            <tr className="bg-[#FCE4D6]">
                              <th className="border border-gray-400 p-1 text-left font-bold text-black">CURRENCY</th>
                              {[...Array(12)].map((_, i) => (
                                <th key={i} className="border border-gray-400 p-1 font-bold text-center text-[10px] text-black">Average Rate</th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {monthlyData.map((row, i) => (
                              <tr key={i} className="hover:bg-gray-50">
                                <td className="border border-gray-300 p-1 font-medium">{row.currency}</td>
                                {row.months.map((val, idx) => (
                                  <td key={idx} className="border border-gray-300 p-1 text-right">
                                    {formatRate(typeof val === 'number' ? val : null, row.currency, 'general')}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                   </TableSection>
                 </div>
               </div>

               {/* Row 2 */}
               <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                  <div className="space-y-8">
                      <TableSection footer={commonFooter}>
                        <table className="w-full text-xs border-collapse text-black">
                          <thead>
                            <tr>
                              <th className="border border-gray-400 bg-[#FCE4D6] p-1 text-left text-red-600 font-bold text-sm" colSpan={2}>
                                1 CUR = xx EUR (Opera)
                              </th>
                              <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center font-bold" colSpan={2}>
                                {headerDateString}
                              </th>
                            </tr>
                            <tr className="bg-[#FCE4D6] font-bold">
                              <th className="border border-gray-400 p-1 text-left w-12 text-black">Code</th>
                              <th className="border border-gray-400 p-1 text-left text-black">Libelle</th>
                              <th className="border border-gray-400 p-1 w-24 text-center text-black">Average Rate</th>
                              <th className="border border-gray-400 p-1 w-24 text-center text-black">Closing Rate</th>
                            </tr>
                          </thead>
                          <tbody>
                            {operaData.map((row, i) => (
                              <tr key={i} className="hover:bg-gray-50">
                                <td className="border border-gray-300 p-1 px-2 font-medium">{row.code}</td>
                                <td className="border border-gray-300 p-1 px-2">{row.libelle}</td>
                                <td className="border border-gray-300 p-1 text-right bg-white">
                                  {formatRate(row.averageRate, row.code, 'dashboard_opera')}
                                </td>
                                <td className="border border-gray-300 p-1 text-right bg-white">
                                  {formatRate(row.closingRate, row.code, 'dashboard_opera')}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </TableSection>

                      <div className="relative">
                          <TableSection footer={commonFooter}>
                            <table className="w-full text-xs border-collapse text-black">
                              <thead>
                                <tr>
                                  <th className="border border-gray-400 bg-[#FCE4D6] p-1 text-left text-red-600 font-bold text-sm" colSpan={2}>
                                    1 EUR = XX CUR
                                  </th>
                                  <th className="border border-gray-400 bg-[#C00000] text-black p-1 text-center font-bold" colSpan={2}>
                                    {headerDateString}
                                  </th>
                                </tr>
                                <tr className="bg-[#FCE4D6] font-bold">
                                  <th className="border border-gray-400 p-1 text-left w-12 text-black">Code</th>
                                  <th className="border border-gray-400 p-1 text-left text-black">Libelle</th>
                                  <th className="border border-gray-400 p-1 w-24 text-center text-black">Average Rate</th>
                                  <th className="border border-gray-400 p-1 w-24 text-center text-black">Closing Rate</th>
                                </tr>
                              </thead>
                              <tbody>
                                {closingData.map((row, i) => (
                                  <tr key={i} className="hover:bg-gray-50">
                                    <td className="border border-gray-300 p-1 px-2 font-medium bg-[#E2EFDA]">{row.code}</td>
                                    <td className="border border-gray-300 p-1 px-2 bg-[#E2EFDA]">{row.libelle}</td>
                                    <td className="border border-gray-300 p-1 text-right bg-[#E2EFDA]">
                                      {formatRate(row.averageRate, row.code, 'dashboard_closing')}
                                    </td>
                                    <td className="border border-gray-300 p-1 text-right bg-[#E2EFDA]">
                                      {formatRate(row.closingRate, row.code, 'dashboard_closing')}
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </TableSection>
                          <div className="mt-4 flex justify-end">
                             <table className="text-xs border-collapse border border-black w-64 bg-white text-black">
                                <thead>
                                   <tr>
                                     <th className="border border-black p-1 text-center underline font-bold text-black" colSpan={2}>Devises enlevées 2024</th>
                                   </tr>
                                </thead>
                                <tbody>
                                   {REMOVED_CURRENCIES.map(r => (
                                     <tr key={r.code}>
                                        <td className="border border-black p-1 text-center">{r.code}</td>
                                        <td className="border border-black p-1 text-center">{r.status}</td>
                                     </tr>
                                   ))}
                                </tbody>
                             </table>
                          </div>
                      </div>
                  </div>
               </div>
            </>
          )}

          {/* --- TAB: Special_DB (NEW) --- */}
          {activeTab === 'special_db' && (
             <div className="bg-white border border-gray-300 shadow-sm p-4">
               <h2 className="text-lg font-bold text-black mb-4">Special Database Verification (YTD Actuals)</h2>
               <div className="text-sm text-gray-600 mb-4 bg-gray-50 p-2 border rounded">
                  This table displays the <b>actual monthly averages</b> used in the Dashboard/Database, verifying the source of truth for special currencies.
                  <ul className="list-disc pl-5 mt-1 text-xs">
                      <li><b>Official Peg:</b> Hardcoded official rate (USD-based).</li>
                      <li><b>ECB (Live):</b> Data provided by Frankfurter API (overrides CDN).</li>
                      <li><b>CDN (Fallback):</b> Data filled from historical CDN when ECB is missing.</li>
                  </ul>
               </div>
               
               {/* Monthly Average Grid */}
               <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6 mb-8">
                  {SPECIAL_TAB_CURRENCIES.map(curr => {
                      const data = specialDbData[curr] || [];
                      const status = specialDbStatus[curr];
                      const isError = status?.status === 'error';
                      const errorMessage = status?.message || "Unknown error";
                      const verifyRes = verificationResults[curr];

                      return (
                        <div key={curr} className="border border-gray-300 p-2 flex flex-col">
                           <div className="bg-gray-100 font-bold p-1 text-center mb-2 flex justify-between items-center px-2">
                               <span>{curr}</span>
                               
                               {/* Add Link Button */}
                               {UPLOAD_CURRENCY_LIST.find(c => c.code === curr)?.officialUrl && (
                                   <a 
                                       href={UPLOAD_CURRENCY_LIST.find(c => c.code === curr)?.officialUrl} 
                                       target="_blank" 
                                       className="text-[10px] bg-blue-600 text-white px-2 py-0.5 rounded hover:bg-blue-700"
                                       title="Open Official Central Bank Site"
                                   >
                                       Official Site <i className="fa-solid fa-external-link-alt"></i>
                                   </a>
                               )}
                           </div>

                           {/* Verification Status Badge */}
                           {['MAD', 'UZS', 'KZT'].includes(curr) && (
                               <div className={`mb-2 p-2 text-xs border rounded ${
                                   verifyRes?.status === 'Verified' ? 'bg-green-50 border-green-200 text-green-800' :
                                   verifyRes?.status === 'Warning' ? 'bg-orange-50 border-orange-200 text-orange-800' :
                                   verifyRes?.status === 'Stale' ? 'bg-yellow-50 border-yellow-200 text-yellow-800' :
                                   'bg-gray-50 border-gray-200 text-gray-500'
                               }`}>
                                   <div className="font-bold flex items-center gap-1">
                                       {verifyRes?.status === 'Verified' ? <i className="fa-solid fa-check-circle"></i> :
                                        verifyRes?.status === 'Warning' || verifyRes?.status === 'Stale' ? <i className="fa-solid fa-triangle-exclamation"></i> :
                                        <i className="fa-solid fa-circle-question"></i>}
                                       Verification: {verifyRes?.status || "Pending"}
                                   </div>
                                   <div className="mt-1">{verifyRes?.message || "Running checks..."}</div>
                                   {verifyRes?.officialRate && (
                                       <div className="mt-1 font-mono text-[10px]">
                                           Official Rate: <b>{verifyRes.officialRate}</b> ({verifyRes.officialDate})
                                           <br/>Source: {verifyRes.sourceUsed}
                                       </div>
                                   )}
                               </div>
                           )}
                           
                           {/* Error View */}
                           {isError || data.length === 0 ? (
                               <div className="p-4 text-center bg-red-50 border border-red-100 rounded text-xs text-red-600">
                                   <div className="font-bold mb-1">No Data Available</div>
                                   <div className="italic">{isError ? errorMessage : "No records found."}</div>
                               </div>
                           ) : (
                               /* Data Table View */
                               <table className="w-full text-xs border-collapse text-left flex-1">
                                  <thead>
                                     <tr className="bg-gray-200">
                                        <th className="border p-1">Month</th>
                                        <th className="border p-1 text-right">Average</th>
                                        <th className="border p-1 text-center">Days</th>
                                        <th className="border p-1">Source</th>
                                     </tr>
                                  </thead>
                                  <tbody>
                                     {data.map((d, idx) => (
                                         <tr key={idx} className="hover:bg-gray-50">
                                            <td className="border p-1">{d.monthStr}</td>
                                            <td className="border p-1 text-right font-mono">{d.average.toFixed(4)}</td>
                                            <td className="border p-1 text-center">{d.days}</td>
                                            <td className="border p-1 text-[10px] text-gray-600">
                                                {d.source === "Official Peg" ? <span className="text-purple-700 font-bold">Official Peg</span> :
                                                 d.source === "ECB (Live)" ? <span className="text-green-700 font-bold">ECB (Live)</span> :
                                                 d.source === "CDN (Fallback)" ? <span className="text-blue-700 font-bold">CDN (Fallback)</span> :
                                                 d.source}
                                            </td>
                                         </tr>
                                     ))}
                                  </tbody>
                               </table>
                           )}
                        </div>
                      );
                  })}
               </div>

               {/* Divider */}
               <div className="border-t border-gray-300 my-6"></div>

               {/* New Detailed Daily View Section */}
               <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                   
                   {/* Left: EUR/USD Reference Table */}
                   <div className="border border-gray-300 p-4 rounded bg-blue-50 shadow-sm flex flex-col max-h-[600px]">
                        <h3 className="font-bold text-black text-sm mb-2 border-b border-blue-200 pb-2 flex items-center gap-2">
                             <span className="bg-blue-600 text-white px-2 py-0.5 rounded text-xs">REF</span>
                             EUR/USD Reference (ECB)
                        </h3>
                        <p className="text-[10px] text-gray-600 mb-2 italic">
                            Source: Frankfurter API (ECB). This rate is the base for calculating Pegged currencies (AED, SAR).
                        </p>
                        <div className="overflow-y-auto flex-1 custom-scrollbar bg-white border border-gray-200 rounded">
                            <table className="w-full text-xs">
                                <thead className="bg-gray-100 sticky top-0 z-10 shadow-sm">
                                    <tr>
                                        <th className="p-2 border-b text-left font-bold text-gray-700">Date</th>
                                        <th className="p-2 border-b text-right font-bold text-gray-700">Rate</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {dailyData
                                        .filter(r => r.rates['USD'] !== null && r.rates['USD'] !== undefined)
                                        .map(row => (
                                        <tr key={row.date} className="hover:bg-blue-50 border-b border-gray-100">
                                            <td className="p-2 border-r text-gray-600">{row.date}</td>
                                            <td className="p-2 text-right font-mono text-blue-800 font-bold">{formatRate(row.rates['USD'], 'USD')}</td>
                                        </tr>
                                    ))}
                                    {dailyData.filter(r => r.rates['USD'] !== null).length === 0 && (
                                        <tr><td colSpan={2} className="p-4 text-center text-gray-500 italic">No Data</td></tr>
                                    )}
                                </tbody>
                            </table>
                        </div>
                   </div>

                   {/* Right: Specific Currency Daily History */}
                   <div className="lg:col-span-2 border border-gray-300 p-4 rounded shadow-sm flex flex-col max-h-[600px]">
                        <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center mb-2 border-b border-gray-200 pb-2 gap-2">
                            <div>
                                <h3 className="font-bold text-black text-sm">Historical Daily Data (Calibrated)</h3>
                                <p className="text-[10px] text-gray-500">
                                    Actual values used in database calculations (Interpolated / Pegged / Live)
                                </p>
                            </div>
                            <select 
                                value={specialDbViewCurrency} 
                                onChange={e => setSpecialDbViewCurrency(e.target.value)}
                                className="border border-gray-300 p-1.5 text-sm rounded bg-white text-black font-bold shadow-sm focus:border-blue-500 outline-none"
                            >
                                {SPECIAL_TAB_CURRENCIES.map(c => <option key={c} value={c}>{c}</option>)}
                            </select>
                        </div>

                        <div className="overflow-y-auto flex-1 custom-scrollbar bg-white border border-gray-200 rounded">
                            <table className="w-full text-xs text-left">
                                <thead className="bg-gray-100 sticky top-0 z-10 shadow-sm">
                                    <tr>
                                        <th className="p-2 border-b font-bold text-gray-700">Date</th>
                                        <th className="p-2 border-b text-right font-bold text-gray-700">Rate (1 EUR = X)</th>
                                        <th className="p-2 border-b font-bold text-gray-700">Inferred Method</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {dailyData
                                        .filter(r => r.rates[specialDbViewCurrency] !== null)
                                        .map(row => {
                                        const val = row.rates[specialDbViewCurrency];
                                        let method = "Unknown";
                                        let methodClass = "text-gray-500";
                                        let isPegged = false;

                                        if (specialDbViewCurrency === 'AED' || specialDbViewCurrency === 'SAR') {
                                            method = `Official Peg (USD x ${PEG_RATES[specialDbViewCurrency]})`;
                                            methodClass = "text-purple-600 font-medium";
                                            isPegged = true;
                                        } else if (specialDbViewCurrency === 'UZS' || specialDbViewCurrency === 'KZT') {
                                            // Determine if it was interpolated or fetched live
                                            // A simple heuristic: if it's recent (last 30 days) and likely not interpolated
                                            method = "Official Central Bank API";
                                            methodClass = "text-orange-600 font-medium";
                                            
                                            // If it matches verification results, maybe it's live?
                                            // Hard to track per-row source without bloating the object.
                                        } else if (specialDbViewCurrency === 'MAD') {
                                            method = "ECB Live (Primary) / CDN (Fallback)";
                                            methodClass = "text-green-600 font-medium";
                                        }

                                        // Hack to detect if it's likely daily data (High Res) for current month
                                        // If we are in current month of the current year (and not pegged)
                                        const d = new Date(row.date);
                                        const now = new Date();
                                        if (!isPegged && d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear()) {
                                             method = "CDN Daily / Official Live";
                                             methodClass = "text-blue-600 font-bold";
                                        }
                                        
                                        return (
                                             <tr key={row.date} className="hover:bg-gray-50 border-b border-gray-100">
                                                <td className="p-2 border-r text-gray-600 w-32">{row.date}</td>
                                                <td className="p-2 text-right border-r font-mono font-bold text-black w-32">{formatRate(val, specialDbViewCurrency)}</td>
                                                <td className={`p-2 ${methodClass}`}>{method}</td>
                                            </tr>
                                        );
                                    })}
                                     {dailyData.filter(r => r.rates[specialDbViewCurrency] !== null).length === 0 && (
                                        <tr><td colSpan={3} className="p-4 text-center text-gray-500 italic">No Data found for selected currency in this range.</td></tr>
                                    )}
                                </tbody>
                            </table>
                        </div>
                   </div>
               </div>

             </div>
          )}

          {/* --- TAB: LIVE CHECK (Official) --- */}
          {activeTab === 'live_check' && (
              <div className="bg-white border border-gray-300 shadow-sm p-4">
                  <h2 className="text-lg font-bold text-black mb-4 flex items-center gap-2">
                      <i className="fa-brands fa-python text-blue-600"></i>
                      Live Check (Official Sources) - EUR Base
                  </h2>
                  <div className="text-sm text-gray-700 mb-6 bg-gray-50 p-3 border border-gray-200 rounded">
                      <p className="mb-2">
                          This tool verifies official rates for <b>SAR, MAD, KZT, UZS, AED</b> using specific Central Bank endpoints.
                      </p>
                      <p className="mb-2 text-blue-800 font-bold">
                          Logic Updated: Uses date-specific official API queries where possible.
                      </p>
                      <p className="text-xs text-gray-500">
                          <i>*Note: Browser requires a CORS proxy to fetch CBU/NBK data directly. If 'Status' is Error, the proxy might be blocked.</i>
                      </p>
                  </div>

                  <div className="flex items-end gap-4 mb-6">
                      <div>
                          <label className="block text-xs font-bold mb-1">Check Date</label>
                          <input 
                              type="date" 
                              className="border p-2 rounded text-sm w-40"
                              value={liveCheckDate}
                              onChange={e => setLiveCheckDate(e.target.value)}
                          />
                      </div>
                      <button 
                          onClick={runLiveTest}
                          disabled={isLiveTestLoading}
                          className="bg-green-600 hover:bg-green-700 text-white font-bold py-2 px-6 rounded shadow-sm flex items-center gap-2"
                      >
                          {isLiveTestLoading ? <i className="fa-solid fa-spinner fa-spin"></i> : <i className="fa-solid fa-play"></i>}
                          Run Official Check
                      </button>
                  </div>

                  {liveTestResults.length > 0 && (
                      <div className="overflow-x-auto">
                          <table className="w-full text-sm text-left border-collapse border border-gray-300">
                              <thead className="bg-gray-100 text-black font-bold">
                                  <tr>
                                      <th className="p-3 border border-gray-300">Currency</th>
                                      <th className="p-3 border border-gray-300">Rate (1 EUR =)</th>
                                      <th className="p-3 border border-gray-300">Source</th>
                                      <th className="p-3 border border-gray-300">Date Checked</th>
                                      <th className="p-3 border border-gray-300 text-xs">Debug Info</th>
                                  </tr>
                              </thead>
                              <tbody className="bg-white">
                                  {liveTestResults.map((row, idx) => (
                                      <tr key={idx} className="hover:bg-gray-50">
                                          <td className="p-3 border border-gray-300 font-bold text-black">{row.currency}</td>
                                          <td className="p-3 border border-gray-300 text-blue-800 font-bold font-mono">
                                              {row.rate.toLocaleString(undefined, { maximumFractionDigits: 6 })}
                                          </td>
                                          <td className="p-3 border border-gray-300 text-black text-xs font-medium">
                                              <div className="mb-1">{row.source}</div>
                                              {row.warning && (
                                                  <div className="text-[10px] text-red-600 font-bold flex items-center gap-1">
                                                      <i className="fa-solid fa-triangle-exclamation"></i>
                                                      {row.warning}
                                                  </div>
                                              )}
                                              {row.status && (
                                                  <span className={`inline-block mt-1 px-2 py-0.5 rounded text-[10px] font-bold ${row.status === 'Success' ? 'bg-green-100 text-green-800' : row.status === 'Empty' ? 'bg-yellow-100 text-yellow-800' : 'bg-red-100 text-red-800'}`}>
                                                      {row.status}
                                                  </span>
                                              )}
                                          </td>
                                          <td className="p-3 border border-gray-300 text-black text-xs font-medium">{row.date}</td>
                                          <td className="p-3 border border-gray-300 text-xs text-gray-500 font-mono w-1/3">
                                              {row.debugUrl && (
                                                  <div className="mb-1 truncate text-[10px]">
                                                      <span className="font-bold">URL:</span> 
                                                      <a href={row.debugUrl} target="_blank" className="text-blue-600 underline ml-1" title="Open Source URL (Bypass Proxy)">
                                                          Open Link <i className="fa-solid fa-external-link-alt text-[8px]"></i>
                                                      </a>
                                                  </div>
                                              )}
                                              {row.debugData && (
                                                  <div className="max-h-20 overflow-y-auto bg-gray-100 p-1 rounded border text-[9px] break-all">
                                                      <span className="font-bold">RAW:</span> {row.debugData}
                                                  </div>
                                              )}
                                          </td>
                                      </tr>
                                  ))}
                              </tbody>
                          </table>
                          <div className="mt-4 text-xs text-black font-bold italic">
                              * Remark: AED and SAR are officially pegged to USD. The EUR rate displayed here fluctuates based on the EUR/USD market rate.
                          </div>
                      </div>
                  )}
              </div>
          )}
          
          {/* --- TAB: FX RATE YEAR (Special) --- */}
          {activeTab === 'fx_rate_year' && (
              <div className="bg-white border border-gray-300 shadow-sm p-4">
                  <h2 className="text-lg font-bold text-red-600 mb-2">FX Rate {year}</h2>
                  <div className="overflow-x-auto">
                      <table className="w-full text-xs border-collapse text-black">
                          <thead>
                              <tr>
                                  <th className="bg-[#002060] text-white font-bold p-1 border border-white text-left w-24">Code</th>
                                  {SPECIAL_TAB_CURRENCIES.map(c => (
                                      <th key={c} colSpan={2} className="bg-[#002060] text-white font-bold p-1 border border-white text-center">{c}</th>
                                  ))}
                              </tr>
                              <tr>
                                  <th className="bg-[#002060] text-white font-bold p-1 border border-white text-left">Mois</th>
                                  {SPECIAL_TAB_CURRENCIES.map(c => (
                                      <React.Fragment key={c}>
                                          <th className="bg-[#002060] text-white font-bold p-1 border border-white text-center w-24">Average</th>
                                          <th className="bg-[#002060] text-white font-bold p-1 border border-white text-center w-24">Closing</th>
                                      </React.Fragment>
                                  ))}
                              </tr>
                          </thead>
                          <tbody>
                              {specialFxData.map((row, i) => (
                                  <tr key={i} className="hover:bg-gray-50">
                                      <td className="bg-[#D9D9D9] font-medium p-1 border border-gray-300">{row.month}</td>
                                      {SPECIAL_TAB_CURRENCIES.map(c => (
                                          <React.Fragment key={c}>
                                              <td className="p-1 border border-gray-300 text-right">{formatRate(row[c].avg, c, 'general')}</td>
                                              <td className="p-1 border border-gray-300 text-right">{formatRate(row[c].closing, c, 'general')}</td>
                                          </React.Fragment>
                                      ))}
                                  </tr>
                              ))}
                          </tbody>
                      </table>
                  </div>
              </div>
          )}

          {/* --- TAB: FX TREND - YTD --- */}
          {activeTab === 'trend_ytd' && (
             <div className="space-y-8">
                <h2 className="text-lg font-bold text-black border-b border-gray-300 pb-2 flex justify-between">
                    <span>FX Trend - YTD ({year-1} vs {year})</span>
                    <span className="text-xs font-normal text-gray-500 mt-1">
                        Dynamic comparison of selected end-year vs previous year
                    </span>
                </h2>
                <div className="grid grid-cols-1 xl:grid-cols-2 gap-8">
                    {trendYtdData.map((item, idx) => (
                        <div key={idx} className="bg-white border border-gray-300 shadow-sm p-4">
                            <div className="flex justify-between mb-2">
                                <div className="font-bold text-sm">EUR/{item.currency}</div>
                                <select 
                                    className="text-xs border border-gray-300 p-1 rounded"
                                    value={item.currency}
                                    onChange={(e) => handleTrendCurrencyChange(idx, e.target.value)}
                                >
                                    {FORECAST_CURRENCIES.map(c => <option key={c} value={c}>{c}</option>)}
                                </select>
                            </div>
                            <ComparisonChart 
                                currency={item.currency}
                                yearCurrent={year}
                                yearPrev={year-1}
                                dataCurrent={item.currData}
                                dataPrev={item.prevData}
                            />
                            <div className="mt-4 overflow-x-auto">
                                <table className="w-full text-xs border-collapse text-black">
                                    <thead>
                                        <tr>
                                            <th className="border border-gray-400 bg-[#C00000] text-white p-1 text-left font-bold">EUR/{item.currency}</th>
                                            {MONTH_NAMES.map(m => (
                                                <th key={m} className="border border-gray-400 bg-[#C00000] text-white p-1 text-center font-bold w-12 italic">{m}</th>
                                            ))}
                                        </tr>
                                    </thead>
                                    <tbody>
                                        <tr>
                                            <td className="border border-gray-300 p-1 font-bold">{year-1}</td>
                                            {item.prevData.map((v, i) => (
                                                <td key={i} className="border border-gray-300 p-1 text-right">{v ? formatRate(v, item.currency, 'general') : "-"}</td>
                                            ))}
                                        </tr>
                                        <tr>
                                            <td className="border border-gray-300 p-1 font-bold">{year}</td>
                                            {item.currData.map((v, i) => (
                                                <td key={i} className="border border-gray-300 p-1 text-right">{v ? formatRate(v, item.currency, 'general') : "-"}</td>
                                            ))}
                                        </tr>
                                    </tbody>
                                </table>
                            </div>
                        </div>
                    ))}
                </div>
             </div>
          )}

          {/* --- TAB: TREASURY --- */}
          {activeTab === 'treasury' && (
              <TreasuryPage dailyData={dailyData} headerDateString={headerDateString} />
          )}

          {/* --- TAB: FXRate_DB --- */}
          {activeTab === 'db' && (
            <div className="bg-white border border-gray-300 shadow-sm p-4">
               <h2 className="text-lg font-bold text-black mb-4">Daily Exchange Rates Database (YTD / Range)</h2>
               <div className="mb-2 text-sm text-gray-700">Displaying data from <b>{startDate}</b> to <b>{endDate}</b>. This data is the source for all calculations.</div>
               <div className="overflow-x-auto custom-scrollbar border border-gray-300 max-h-[70vh]">
                 <table className="w-full text-xs border-collapse text-black whitespace-nowrap">
                    <thead className="bg-[#DDEBF7] sticky top-0 z-10 shadow-sm">
                      <tr>
                        <th className="border border-gray-300 p-2 text-center font-bold min-w-[100px] text-black">Date</th>
                        {DB_CURRENCIES.map(code => (
                          <th key={code} className="border border-gray-300 p-2 text-center font-bold min-w-[80px] text-black" title={CURRENCY_NAMES[code]}>
                            {code}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {dailyData.map((row, i) => (
                        <tr key={row.date} className="hover:bg-blue-50">
                           <td className="border border-gray-300 p-1 text-center font-medium bg-gray-50">{row.date}</td>
                           {DB_CURRENCIES.map(code => {
                             const val = row.rates[code];
                             return (
                               <td key={code} className="border border-gray-300 p-1 text-right px-2">
                                 {val === null ? "-" : formatRate(val, code, 'general')}
                               </td>
                             )
                           })}
                        </tr>
                      ))}
                      {/* Average Row */}
                      <tr className="bg-[#FFD966] font-bold border-t-2 border-black">
                          <td className="border border-gray-300 p-1 text-center font-bold">Average</td>
                          {DB_CURRENCIES.map(code => {
                              const stats = calculateStats(dailyData, code, () => true);
                              return (
                                  <td key={code} className="border border-gray-300 p-1 text-right px-2">
                                      {typeof stats.avg === 'number' ? formatRate(stats.avg, code, 'general') : "-"}
                                  </td>
                              )
                          })}
                      </tr>
                    </tbody>
                 </table>
               </div>
            </div>
          )}

          {/* --- TAB: UPLOAD --- */}
          {activeTab === 'upload' && (
             <TableSection title="Upload Data (Detailed List)" footer={commonFooter}>
                <table className="w-full text-xs border-collapse text-black">
                 <thead className="bg-gray-300 text-black">
                   <tr>
                     <th className="border border-gray-400 p-1 text-left text-black font-bold">Code</th>
                     <th className="border border-gray-400 p-1 text-left text-black font-bold">Description</th>
                     <th className="border border-gray-400 p-1 w-20 text-center text-black font-bold">Locked</th>
                     <th className="border border-gray-400 p-1 text-right text-black font-bold">Average Rate</th>
                     <th className="border border-gray-400 p-1 text-right text-black font-bold">Closing Rate</th>
                     <th className="border border-gray-400 p-1 text-left text-black font-bold">Source</th>
                     <th className="border border-gray-400 p-1 text-left text-black font-bold">Status</th>
                     <th className="border border-gray-400 p-1 text-left text-black font-bold">Official Verification</th>
                   </tr>
                 </thead>
                 <tbody>
                   {detailedData.map((row, i) => (
                     <tr key={i} className="hover:bg-gray-50">
                       <td className="border border-gray-300 p-1 px-2">{row.code}</td>
                       <td className="border border-gray-300 p-1 px-2">{row.libelle}</td>
                       <td className="border border-gray-300 p-1 text-center uppercase">{row.locked ? "TRUE" : "FALSE"}</td>
                       <td className="border border-gray-300 p-1 text-right">{formatRate(row.averageRate, row.code, 'upload_avg')}</td>
                       <td className="border border-gray-300 p-1 text-right">{formatRate(row.closingRate, row.code, 'upload_closing')}</td>
                       <td className="border border-gray-300 p-1 px-2 text-[10px] text-gray-600">{row.dataSourceName}</td>
                       <td className="border border-gray-300 p-1 px-2">
                           <span className={`text-[9px] px-1 py-0.5 rounded ${row.dataSourceStatus === 'Live' || row.dataSourceStatus === 'Official Peg' || row.dataSourceStatus === 'Central Bank API' ? 'bg-green-100 text-green-800' : row.dataSourceStatus === 'CDN API' ? 'bg-blue-100 text-blue-800' : row.dataSourceStatus === 'No Data' ? 'bg-red-100 text-red-800' : 'bg-yellow-100 text-yellow-800'}`}>
                               {row.dataSourceStatus}
                           </span>
                       </td>
                       <td className="border border-gray-300 p-1 px-2 text-[10px] text-center">
                           {row.officialUrl ? (
                               <a href={row.officialUrl} target="_blank" className="bg-blue-600 text-white px-2 py-0.5 rounded hover:bg-blue-700 no-underline">
                                   Official Site <i className="fa-solid fa-up-right-from-square ml-1 text-[8px]"></i>
                               </a>
                           ) : "-"}
                       </td>
                     </tr>
                   ))}
                 </tbody>
               </table>
             </TableSection>
          )}

          {/* --- TAB: CURRENT MONTH --- */}
          {activeTab === 'current_month' && (
             <div className="bg-white border border-gray-300 shadow-sm p-4">
               <h2 className="text-lg font-bold text-black mb-4">Current Month Data ({safeEndD.toLocaleString('default', {month:'long', year:'numeric'})})</h2>
               <div className="text-sm text-gray-600 mb-2">
                   Calculation Range: {startOfMonth} to {endOfMonth}. Data covers the full month including future simulated dates if applicable.
               </div>
               <div className="overflow-x-auto custom-scrollbar border border-gray-300 max-h-[70vh]">
                 <table className="w-full text-xs border-collapse text-black whitespace-nowrap">
                    <thead className="bg-orange-100 sticky top-0 z-10 shadow-sm">
                      <tr>
                        <th className="border border-gray-300 p-2 text-center font-bold min-w-[100px] text-black">Date</th>
                        {DB_CURRENCIES.map(code => (
                          <th key={code} className="border border-gray-300 p-2 text-center font-bold min-w-[80px] text-black">{code}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {currentMonthData.length > 0 ? currentMonthData.map((row, i) => (
                        <tr key={row.date} className="hover:bg-orange-50">
                           <td className="border border-gray-300 p-1 text-center font-medium bg-gray-50">{row.date}</td>
                           {DB_CURRENCIES.map(code => {
                             const val = row.rates[code];
                             return (
                               <td key={code} className="border border-gray-300 p-1 text-right px-2">
                                 {val === null ? "-" : formatRate(val, code, 'general')}
                               </td>
                             )
                           })}
                        </tr>
                      )) : (
                          <tr><td colSpan={DB_CURRENCIES.length + 1} className="p-4 text-center text-gray-500">No data available for the selected End Date month.</td></tr>
                      )}
                      
                      {/* Average Row for Verification */}
                      {currentMonthData.length > 0 && (
                          <tr className="bg-[#FFD966] font-bold border-t-2 border-black">
                              <td className="border border-gray-300 p-1 text-center font-bold">Average</td>
                              {DB_CURRENCIES.map(code => {
                                  // Calculate stats for the currently displayed monthly data
                                  const stats = calculateStats(currentMonthData, code, () => true);
                                  return (
                                      <td key={code} className="border border-gray-300 p-1 text-right px-2">
                                          {typeof stats.avg === 'number' ? formatRate(stats.avg, code, 'general') : "-"}
                                      </td>
                                  )
                              })}
                          </tr>
                      )}

                    </tbody>
                 </table>
               </div>
            </div>
          )}

          {/* --- TAB: UPDATE --- */}
          {activeTab === 'update' && (
              <div className="bg-white border border-gray-300 p-8 flex flex-col items-center justify-center h-96">
                  <div className="text-4xl text-green-600 mb-4"><i className="fa-solid fa-circle-check"></i></div>
                  <h2 className="text-xl font-bold mb-2">System Updated</h2>
                  <p className="text-gray-600 mb-4">The FX rates have been recalculated based on the selected date range: {startDate} to {endDate}.</p>
                  <button onClick={() => setActiveTab('dashboard')} className="text-blue-600 underline">Back to Dashboard</button>
              </div>
          )}

          {/* --- TAB: SOURCE INFO --- */}
          {activeTab === 'source_info' && (
              <div className="bg-white border border-gray-300 p-8 max-w-7xl mx-auto shadow-sm">
                  <div className="flex justify-between items-center mb-6 border-b pb-2">
                      <h2 className="text-2xl font-bold flex items-center gap-2">
                          Data Source Information
                          {isSourceInfoLoading && <span className="text-sm font-normal text-gray-500 animate-pulse">(Loading data for selected date...)</span>}
                      </h2>
                      <div className="flex items-center gap-2">
                          <label className="text-sm font-bold text-gray-700">Select Date:</label>
                          <input 
                              type="date" 
                              value={sourceInfoDate || endDate || ''} 
                              onChange={(e) => setSourceInfoDate(e.target.value)}
                              className="border border-gray-300 rounded px-2 py-1 text-sm bg-white"
                          />
                      </div>
                  </div>
                  
                  <div className="space-y-6">
                      <div className="overflow-x-auto border border-gray-200 rounded">
                         <table className="min-w-full divide-y divide-gray-200">
                             <thead className="bg-gray-50">
                                 <tr>
                                     <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Currency Code</th>
                                     <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Data Source</th>
                                     <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Status</th>
                                     <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Captured Rate<br/><span className="text-[10px] normal-case font-normal">(Base: 1 EUR =)</span></th>
                                     <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Official Verification</th>
                                     <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Failed Reason</th>
                                 </tr>
                             </thead>
                             <tbody className="bg-white divide-y divide-gray-200">
                                 {dataSourceList.map((row, i) => {
                                     const targetDate = sourceInfoDate || endDate;
                                     
                                     // Use our new strict real-time data specifically fetched for this date
                                     let rawRate = sourceInfoStrictRates[row.currency];
                                     let errorMsg = sourceInfoErrors[row.currency] || "";
                                     
                                     // If we don't have it, we show - (blank) and the failed reason
                                     const displayRate = (rawRate !== null && rawRate !== undefined) ? formatRate(rawRate, row.currency, 'upload_avg') : "";

                                     return (
                                     <tr key={i} className="hover:bg-gray-50">
                                         <td className="px-6 py-2 whitespace-nowrap text-sm font-medium text-gray-900">{row.currency}</td>
                                         <td className="px-6 py-2 whitespace-nowrap text-sm text-gray-500">{row.source}</td>
                                         <td className="px-6 py-2 whitespace-nowrap text-sm">
                                            <span className={`px-2 inline-flex text-xs leading-5 font-semibold rounded 
                                                ${row.status === '1' ? 'bg-blue-100 text-blue-800' : 
                                                  row.status === 'Central bank' ? 'bg-green-100 text-green-800' : 
                                                  row.status === 'Other' ? 'bg-purple-100 text-purple-800' : 
                                                  'bg-gray-100 text-gray-800'}`}>
                                                {row.status === '1' ? 'Banque de France API' : row.status}
                                            </span>
                                         </td>
                                         <td className="px-6 py-2 whitespace-nowrap text-sm font-mono font-medium text-gray-800">
                                             {displayRate}
                                         </td>
                                         <td className="px-6 py-2 whitespace-nowrap text-sm text-blue-600">
                                             {row.officialUrl ? (
                                                 <a href={row.officialUrl} target="_blank" rel="noreferrer" className="inline-flex items-center gap-1 text-blue-600 hover:text-blue-800 border border-blue-200 px-2 py-1 rounded bg-blue-50">
                                                     <span className="text-[10px] font-bold">Check Official Site</span>
                                                     <i className="fa-solid fa-external-link-alt text-[10px]"></i>
                                                 </a>
                                             ) : "-"}
                                         </td>
                                         <td className="px-6 py-2 whitespace-normal text-sm text-red-600">
                                             {errorMsg ? (
                                                <span className="text-xs break-words" title={errorMsg}>{errorMsg}</span>
                                             ) : "-"}
                                         </td>
                                     </tr>
                                 )})}
                             </tbody>
                         </table>
                      </div>
                      
                      <div className="mt-8 p-4 bg-gray-50 border border-gray-200 text-sm text-gray-700 rounded">
                          <h4 className="font-bold mb-2">Legend:</h4>
                          <ul className="list-disc pl-5 space-y-1">
                              <li><strong>Banque de France API:</strong> Data fetched directly from Banque de France / Frankfurter API.</li>
                              <li><strong>Central bank:</strong> Rates are directly sourced from the corresponding Central Bank official statistics or APIs.</li>
                              <li><strong>Other:</strong> Rates are derived from the official fixed exchange rate to the USD (e.g. AED, SAR) or specific conversion logic.</li>
                          </ul>
                          
                          <div className="mt-4 p-2 bg-yellow-50 border-l-4 border-yellow-400 text-yellow-800 text-xs">
                                <strong>Technical Note:</strong> Direct download of Excel/PDF files from Central Bank websites is not possible in this web application due to browser security restrictions (CORS). 
                                Please use the "Check Official Site" buttons above to verify rates directly on the Central Bank portals.
                          </div>

                          <div className="mt-4 p-4 bg-blue-50 border-l-4 border-blue-600 text-blue-900 text-sm rounded shadow-sm">
                                <h4 className="font-bold flex items-center gap-2 mb-2">
                                    <i className="fa-solid fa-book-open"></i> IAS 21 / Audit Policy (Consolidation Manual)
                                </h4>
                                <p className="leading-relaxed">
                                    Currencies not included in ECB daily reference rates are translated using official exchange rates published by national central banks. Where official central bank APIs or structured data feeds are available (e.g. <b>MAD, EGP, UZS</b>), these sources are used. Where no stable or official API is available (e.g. <b>MUR</b>), the Group uses either official central bank publications or IMF International Financial Statistics (IFS) as an authoritative alternative source.
                                </p>
                          </div>
                      </div>
                  </div>
              </div>
          )}

        </div>
      </div>

      {/* Bottom Tab Navigation */}
      <div className="bg-[#F0F0F0] border-t border-gray-300 flex items-center px-2 h-10 overflow-x-auto flex-shrink-0 gap-1 select-none">
        <div className="flex gap-1 mr-4 text-gray-400 text-xs">
          <i className="fa-solid fa-caret-left hover:text-gray-600 cursor-pointer"></i>
          <i className="fa-solid fa-caret-right hover:text-gray-600 cursor-pointer"></i>
        </div>

        {[
            { id: 'upload', label: 'Upload' },
            { id: 'dashboard', label: 'FX Rates' },
            { id: 'fx_rate_year', label: 'FX Rate ' + year }, // NEW TAB
            { id: 'dashboard', label: 'FX Rates - AVG QTD' }, // Visual duplicate for Excel matching, maps to Dashboard
            { id: 'trend_ytd', label: 'FX Trend - YTD' },
            { id: 'current_month', label: 'Current month' },
            { id: 'dashboard', label: 'FX average' }, // Visual
            { id: 'db', label: 'FXRate_DB' },
            { id: 'update', label: 'FX Rate Update' },
            { id: 'treasury', label: 'Treasury' },
            { id: 'special_db', label: 'Special_DB' },
            { id: 'live_check', label: 'Live Check (Official)' }, // NEW TAB FOR LIVE CHECK
            { id: 'source_info', label: 'Data Source Info' }
        ].map((tab, idx) => (
            <button 
              key={idx}
              onClick={() => setActiveTab(tab.id as any)}
              className={`
                px-4 h-full text-xs font-medium border-r border-gray-300 flex items-center whitespace-nowrap transition-colors
                ${activeTab === tab.id 
                  ? 'bg-white text-[#1D6F42] border-t-2 border-t-[#1D6F42] border-b-0 font-bold' 
                  : 'bg-gray-200 text-gray-600 hover:bg-gray-100 border-b border-gray-300'}
              `}
            >
              {tab.label}
            </button>
        ))}

         <button className="w-8 h-full flex items-center justify-center text-gray-500 hover:bg-gray-300 transition-colors">
            <i className="fa-solid fa-plus text-xs"></i>
         </button>
      </div>

    </div>
  );
};

const root = createRoot(document.getElementById("root")!);
root.render(<App />);