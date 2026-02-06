#!/usr/bin/env node
/**
 * scrape.js — MPGStats Ligue 1 Player Statistics Scraper
 *
 * Fetches all Ligue 1 player statistics from the MPGStats backend API
 * and exports them to an Excel (.xlsx) file.
 *
 * Primary API: https://backend.mpgstats.fr/leagues/Ligue-1_v2.json
 * Fallbacks:   https://backend.mlnstats.com/leagues/Ligue-1_v2.json
 *              https://api.mlnstats.com/leagues/Ligue-1
 *
 * JSON field mapping (abbreviated keys from API):
 *  Player: f=firstName, n=lastName, fp=position, r=price, s=stats, p=performances, a=auction, la=longAuction
 *  Stats:  a=average, g=goals, n=matchs, Oa/Og/On=prev season, p=daily stats map
 *  StatsDay: n=average, g=goals
 *  Championship: p=players, bD=buildDate, mL=leagueInfos
 */

const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36';

const API_ENDPOINTS = [
  'https://backend.mpgstats.fr/leagues/Ligue-1_v2.json',
  'https://backend.mlnstats.com/leagues/Ligue-1_v2.json',
  'https://api.mlnstats.com/leagues/Ligue-1',
  'https://backend.mpgstats.fr/leagues/Ligue-1.json',
  'https://backend.mpgstats.fr/leagues/Ligue-1_v3.json',
];

const POSITION_MAP = {
  1: 'Gardien',
  2: 'Défenseur',
  3: 'Milieu',
  4: 'Attaquant',
  G: 'Gardien',
  D: 'Défenseur',
  M: 'Milieu',
  A: 'Attaquant',
};

// ---------- Fetch helpers ----------

async function fetchWithTimeout(url, timeoutMs = 30000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const res = await fetch(url, {
      headers: {
        'User-Agent': USER_AGENT,
        'Accept': 'application/json, */*',
        'Accept-Language': 'fr-FR,fr;q=0.9,en;q=0.8',
        'Referer': 'https://www.mpgstats.fr/',
        'Origin': 'https://www.mpgstats.fr',
      },
      signal: controller.signal,
      redirect: 'follow',
    });
    clearTimeout(timer);
    return res;
  } catch (err) {
    clearTimeout(timer);
    throw err;
  }
}

async function fetchJSON(url) {
  const res = await fetchWithTimeout(url);
  if (!res.ok) {
    throw new Error(`HTTP ${res.status} from ${url}`);
  }
  const text = await res.text();
  // The API sometimes returns a JSON-encoded string (escaped double-quotes)
  // Try parsing directly first, then parse the inner string
  try {
    return JSON.parse(text);
  } catch {
    // Try stripping outer quotes and unescaping
    if (text.startsWith('"') && text.endsWith('"')) {
      const inner = text.slice(1, -1).replace(/\\"/g, '"').replace(/\\\\/g, '\\');
      return JSON.parse(inner);
    }
    throw new Error(`Invalid JSON from ${url}: ${text.substring(0, 200)}`);
  }
}

// ---------- Data extraction ----------

/**
 * Parse the v2 JSON format used by backend.mpgstats.fr
 * The "p" field contains players as an array of [id, playerObj] pairs (Map entries).
 */
function extractPlayersV2(data) {
  const players = [];
  let rawPlayers = null;

  // The data may be the championship object directly, or nested
  if (data.p) {
    rawPlayers = data.p;
  } else if (data.players) {
    rawPlayers = data.players;
  } else if (data.data?.p) {
    rawPlayers = data.data.p;
  }

  if (!rawPlayers) {
    // Try to find players array anywhere in the object
    const keys = Object.keys(data);
    for (const key of keys) {
      const val = data[key];
      if (Array.isArray(val) && val.length > 20) {
        rawPlayers = val;
        console.log(`  Found players array under key "${key}" (${val.length} entries)`);
        break;
      }
    }
  }

  if (!rawPlayers) {
    console.log('  Available top-level keys:', Object.keys(data).join(', '));
    return players;
  }

  // The v2 format uses Map-style arrays: [id1, obj1, id2, obj2, ...]
  if (Array.isArray(rawPlayers)) {
    for (let i = 0; i < rawPlayers.length; i++) {
      const item = rawPlayers[i];
      if (typeof item === 'object' && item !== null && !Array.isArray(item)) {
        players.push(item);
      } else if (typeof item === 'number' || typeof item === 'string') {
        // This might be an ID, the next item should be the player object
        if (i + 1 < rawPlayers.length && typeof rawPlayers[i + 1] === 'object') {
          const playerObj = rawPlayers[i + 1];
          playerObj._id = item;
          players.push(playerObj);
          i++; // skip next
        }
      }
    }
  } else if (typeof rawPlayers === 'object') {
    // Object with IDs as keys
    for (const [id, playerObj] of Object.entries(rawPlayers)) {
      if (typeof playerObj === 'object') {
        playerObj._id = id;
        players.push(playerObj);
      }
    }
  }

  return players;
}

/**
 * Convert a raw player object (with abbreviated keys) to a readable row.
 */
function playerToRow(raw, leagueInfos) {
  const stats = raw.s || raw.stats || {};
  const auction = raw.a || raw.auction || {};
  const longAuction = raw.la || raw.longAuction || {};
  const dailyStats = stats.p || stats.performances || {};

  // Calculate recent form (last 5 and last 8 matches)
  let recentAvg5 = null;
  let recentAvg8 = null;
  let recentGoals5 = 0;
  let recentGoals8 = 0;
  if (dailyStats && typeof dailyStats === 'object') {
    const days = Object.keys(dailyStats)
      .map(Number)
      .filter(n => !isNaN(n))
      .sort((a, b) => b - a);

    const last5 = days.slice(0, 5);
    const last8 = days.slice(0, 8);

    if (last5.length > 0) {
      const sum5 = last5.reduce((s, d) => s + (dailyStats[d]?.n || dailyStats[d]?.average || 0), 0);
      recentAvg5 = Math.round((sum5 / last5.length) * 100) / 100;
      recentGoals5 = last5.reduce((s, d) => s + (dailyStats[d]?.g || dailyStats[d]?.goals || 0), 0);
    }
    if (last8.length > 0) {
      const sum8 = last8.reduce((s, d) => s + (dailyStats[d]?.n || dailyStats[d]?.average || 0), 0);
      recentAvg8 = Math.round((sum8 / last8.length) * 100) / 100;
      recentGoals8 = last8.reduce((s, d) => s + (dailyStats[d]?.g || dailyStats[d]?.goals || 0), 0);
    }
  }

  // Position
  const posCode = raw.fp || raw.position || raw.po || '';
  const position = POSITION_MAP[posCode] || POSITION_MAP[String(posCode)] || posCode || '';

  // Name
  const firstName = raw.f || raw.firstName || '';
  const lastName = raw.n || raw.lastName || raw.name || '';
  const fullName = firstName && lastName ? `${firstName} ${lastName}` : lastName || firstName || 'Unknown';

  // Club
  const club = raw.c || raw.club || raw.team || raw.t || '';

  // Matches & season stats
  const matchs = stats.n || stats.matchs || stats.matches || 0;
  const average = stats.a || stats.average || 0;
  const goals = stats.g || stats.goals || 0;

  // Previous season
  const oldAvg = stats.Oa || stats.oldAverage || null;
  const oldGoals = stats.Og || stats.oldGoals || null;
  const oldMatchs = stats.On || stats.oldMatchs || null;

  // Price / quotation
  const price = raw.r || raw.price || raw.quotation || '';

  // Auction values
  const auctionAvg = auction.a || auction.average || '';
  const auctionMin = auction.m || auction.min || '';
  const auctionMax = auction.x || auction.max || '';
  const longAuctionAvg = longAuction.a || longAuction.average || '';

  // Additional stats (may or may not be present depending on API version)
  const assists = raw.as || raw.assists || stats.as || stats.assists || '';
  const minutesPlayed = raw.mi || raw.minutes || stats.mi || stats.minutes || '';
  const yellowCards = raw.yc || raw.yellowCards || stats.yc || '';
  const redCards = raw.rc || raw.redCards || stats.rc || '';
  const ownGoals = raw.og || raw.ownGoals || stats.og || '';
  const penaltiesMissed = raw.pm || stats.pm || '';
  const saves = raw.sv || stats.sv || '';
  const cleanSheets = raw.cs || stats.cs || '';
  const shots = raw.sh || stats.sh || '';
  const shotsOnTarget = raw.sot || stats.sot || '';
  const dribbles = raw.dr || stats.dr || '';
  const keyPasses = raw.kp || stats.kp || '';
  const interceptions = raw.ic || stats.ic || '';
  const tackles = raw.tk || stats.tk || '';
  const chancesCreated = raw.cc || stats.cc || '';

  // Max day (league infos)
  const maxDay = leagueInfos?.aS?.mD || leagueInfos?.lS?.mD || '';

  // Titularisation rate
  const titularRate = maxDay && matchs ? Math.round((matchs / maxDay) * 100) : '';

  return {
    'Nom': fullName,
    'Poste': position,
    'Club': club,
    'Note Moyenne': average ? Math.round(average * 100) / 100 : '',
    'Note 5 derniers matchs': recentAvg5 || '',
    'Note 8 derniers matchs': recentAvg8 || '',
    'Matchs joués': matchs,
    'Buts': goals,
    'Buts 5 derniers': recentGoals5 || '',
    'Buts 8 derniers': recentGoals8 || '',
    'Passes décisives': assists,
    'Minutes jouées': minutesPlayed,
    'Cotation / Prix MPG': price,
    'Enchère moyenne': auctionAvg,
    'Enchère min': auctionMin,
    'Enchère max': auctionMax,
    'Enchère longue moyenne': longAuctionAvg,
    'Fiabilité (% titularisation)': titularRate ? `${titularRate}%` : '',
    'Tirs': shots,
    'Tirs cadrés': shotsOnTarget,
    'Dribbles réussis': dribbles,
    'Passes clés': keyPasses,
    'Occasions créées': chancesCreated,
    'Interceptions': interceptions,
    'Tacles': tackles,
    'Cartons jaunes': yellowCards,
    'Cartons rouges': redCards,
    'Buts contre son camp': ownGoals,
    'Penalties manqués': penaltiesMissed,
    'Arrêts (gardien)': saves,
    'Clean sheets': cleanSheets,
    'Note saison précédente': oldAvg ? Math.round(oldAvg * 100) / 100 : '',
    'Buts saison précédente': oldGoals ?? '',
    'Matchs saison précédente': oldMatchs ?? '',
    'ID': raw._id || '',
  };
}

// ---------- Puppeteer fallback (if available) ----------

async function tryPuppeteerScrape() {
  let puppeteer;
  try {
    puppeteer = require('puppeteer-core');
  } catch {
    try {
      puppeteer = require('puppeteer');
    } catch {
      console.log('  Puppeteer not available, skipping browser-based scraping');
      return null;
    }
  }

  // Find Chrome/Chromium
  const chromePaths = [
    '/usr/bin/chromium-browser',
    '/usr/bin/chromium',
    '/usr/bin/google-chrome',
    '/usr/bin/google-chrome-stable',
    '/snap/bin/chromium',
    process.env.CHROME_PATH,
  ].filter(Boolean);

  let executablePath = null;
  for (const p of chromePaths) {
    if (fs.existsSync(p)) {
      executablePath = p;
      break;
    }
  }

  if (!executablePath) {
    console.log('  No Chrome/Chromium binary found, skipping browser scraping');
    return null;
  }

  console.log(`  Launching browser: ${executablePath}`);
  const browser = await puppeteer.launch({
    headless: 'new',
    executablePath,
    args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage'],
  });

  try {
    const page = await browser.newPage();
    await page.setViewport({ width: 1920, height: 1080 });
    await page.setUserAgent(USER_AGENT);

    const interceptedAPIs = [];
    page.on('response', async (response) => {
      const url = response.url();
      const ct = response.headers()['content-type'] || '';
      if (ct.includes('json')) {
        try {
          const body = await response.json();
          interceptedAPIs.push({ url, body, size: JSON.stringify(body).length });
        } catch { /* ignore */ }
      }
    });

    console.log('  Navigating to mpgstats.fr/players/Ligue-1/custom ...');
    await page.goto('https://www.mpgstats.fr/players/Ligue-1/custom', {
      waitUntil: 'networkidle2',
      timeout: 60000,
    });
    await new Promise(r => setTimeout(r, 8000));

    // Try to get Nuxt store data
    const nuxtData = await page.evaluate(() => {
      try {
        return window.__NUXT__?.data || window.__NUXT__?.state || null;
      } catch { return null; }
    });

    // Take screenshot
    await page.screenshot({ path: path.join(__dirname, 'recon-screenshot.png'), fullPage: true });

    // Save HTML
    const html = await page.content();
    fs.writeFileSync(path.join(__dirname, 'recon-page.html'), html);

    // Scrape DOM table
    const tableData = await page.evaluate(() => {
      const tables = document.querySelectorAll('table');
      if (!tables.length) return null;
      // Find biggest table
      let bestTable = tables[0];
      for (const t of tables) {
        if (t.querySelectorAll('tr').length > bestTable.querySelectorAll('tr').length) {
          bestTable = t;
        }
      }
      const headers = [...bestTable.querySelectorAll('thead th')].map(th => th.textContent.trim());
      const rows = [...bestTable.querySelectorAll('tbody tr')].map(tr =>
        [...tr.querySelectorAll('td')].map(td => td.textContent.trim())
      );
      return { headers, rows };
    });

    await browser.close();

    return { interceptedAPIs, nuxtData, tableData };
  } catch (err) {
    console.log(`  Puppeteer error: ${err.message}`);
    await browser.close();
    return null;
  }
}

// ---------- Excel export ----------

function exportToExcel(rows, filename) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(rows);

  // Auto-width columns
  const colWidths = {};
  for (const row of rows) {
    for (const [key, val] of Object.entries(row)) {
      const len = Math.max(String(key).length, String(val || '').length);
      colWidths[key] = Math.min(Math.max(colWidths[key] || 0, len), 40);
    }
  }
  ws['!cols'] = Object.values(colWidths).map(w => ({ wch: w + 2 }));

  XLSX.utils.book_append_sheet(wb, ws, 'Joueurs Ligue 1');
  XLSX.writeFile(wb, filename);
  return filename;
}

// ---------- Validation ----------

function validateData(rows) {
  console.log('\n--- Validation ---\n');

  console.log(`  Total joueurs: ${rows.length}`);

  if (rows.length < 100) {
    console.log('  WARNING: Moins de 100 joueurs, données potentiellement incomplètes');
  } else if (rows.length >= 500) {
    console.log('  OK: 500+ joueurs trouvés (effectif complet)');
  } else {
    console.log(`  INFO: ${rows.length} joueurs (effectif partiel possible)`);
  }

  // Check for Thauvin
  const thauvin = rows.find(r =>
    r.Nom?.toLowerCase().includes('thauvin')
  );
  if (thauvin) {
    console.log('\n  Florian Thauvin trouvé:');
    for (const [key, val] of Object.entries(thauvin)) {
      if (val !== '' && val !== undefined && val !== null) {
        console.log(`    ${key}: ${val}`);
      }
    }
  } else {
    console.log('  WARNING: Florian Thauvin non trouvé dans les données');
  }

  // Check empty columns
  const columns = Object.keys(rows[0] || {});
  const emptyCols = columns.filter(col =>
    rows.every(r => r[col] === '' || r[col] === undefined || r[col] === null)
  );
  if (emptyCols.length > 0) {
    console.log(`\n  WARNING: Colonnes vides: ${emptyCols.join(', ')}`);
  }

  // Position distribution
  const positionCounts = {};
  for (const row of rows) {
    const pos = row.Poste || 'Inconnu';
    positionCounts[pos] = (positionCounts[pos] || 0) + 1;
  }
  console.log('\n  Répartition par poste:');
  for (const [pos, count] of Object.entries(positionCounts).sort((a, b) => b[1] - a[1])) {
    console.log(`    ${pos}: ${count}`);
  }

  // Club distribution
  const clubCounts = {};
  for (const row of rows) {
    const club = row.Club || 'Inconnu';
    clubCounts[club] = (clubCounts[club] || 0) + 1;
  }
  const clubs = Object.keys(clubCounts).filter(c => c !== 'Inconnu');
  console.log(`\n  Clubs: ${clubs.length} clubs trouvés`);
  if (clubs.length > 0 && clubs.length <= 30) {
    for (const [club, count] of Object.entries(clubCounts).sort((a, b) => b[1] - a[1])) {
      console.log(`    ${club}: ${count} joueurs`);
    }
  }
}

// ---------- Main ----------

async function main() {
  console.log('╔══════════════════════════════════════════════════════════╗');
  console.log('║     MPGStats Ligue 1 — Scraper & Excel Export          ║');
  console.log('╚══════════════════════════════════════════════════════════╝\n');

  let rawData = null;
  let sourceEndpoint = null;

  // Step 1: Try direct API endpoints
  console.log('Step 1: Trying direct API endpoints...\n');
  for (const url of API_ENDPOINTS) {
    console.log(`  Trying: ${url}`);
    try {
      rawData = await fetchJSON(url);
      sourceEndpoint = url;
      console.log(`  SUCCESS! Got data from ${url}`);
      console.log(`  Response size: ~${JSON.stringify(rawData).length} bytes`);
      break;
    } catch (err) {
      console.log(`  Failed: ${err.message}`);
    }
  }

  // Step 2: Try Puppeteer fallback if API failed
  if (!rawData) {
    console.log('\nStep 2: Trying Puppeteer browser-based scraping...\n');
    const puppeteerResult = await tryPuppeteerScrape();

    if (puppeteerResult) {
      // Check intercepted APIs
      if (puppeteerResult.interceptedAPIs.length > 0) {
        console.log(`  Intercepted ${puppeteerResult.interceptedAPIs.length} API responses`);
        // Find the largest JSON response (likely player data)
        const sorted = puppeteerResult.interceptedAPIs.sort((a, b) => b.size - a.size);
        for (const api of sorted) {
          console.log(`  API: ${api.url} (${api.size} bytes)`);
        }
        rawData = sorted[0]?.body;
        sourceEndpoint = sorted[0]?.url;
      }

      // Check Nuxt store
      if (!rawData && puppeteerResult.nuxtData) {
        console.log('  Found __NUXT__ data');
        rawData = puppeteerResult.nuxtData;
        sourceEndpoint = 'window.__NUXT__';
      }
    }
  }

  if (!rawData) {
    console.error('\nERROR: Could not fetch data from any source.');
    console.error('Possible causes:');
    console.error('  - No network access (sandbox environment)');
    console.error('  - API endpoints have changed');
    console.error('  - Rate limiting / IP blocking');
    console.error('\nTo run this script successfully, ensure:');
    console.error('  1. You have internet access');
    console.error('  2. Install Puppeteer with Chrome: npm install puppeteer');
    console.error('  3. Run: node scrape.js');
    process.exit(1);
  }

  // Step 3: Extract player data
  console.log('\nStep 3: Extracting player data...\n');

  // Save raw data for debugging
  fs.writeFileSync(
    path.join(__dirname, 'raw-api-response.json'),
    JSON.stringify(rawData, null, 2)
  );
  console.log('  Raw API response saved to raw-api-response.json');

  // Get league infos
  const leagueInfos = rawData.mL || rawData.infos || null;
  if (leagueInfos) {
    console.log(`  League: ${leagueInfos.cN || leagueInfos.name || 'Unknown'}`);
  }

  const rawPlayers = extractPlayersV2(rawData);
  console.log(`  Extracted ${rawPlayers.length} raw player entries`);

  if (rawPlayers.length === 0) {
    console.error('  ERROR: No players extracted. Check raw-api-response.json for debugging.');
    // Log structure hints
    console.log('  Data type:', typeof rawData);
    if (typeof rawData === 'object') {
      console.log('  Top-level keys:', Object.keys(rawData).join(', '));
      for (const [k, v] of Object.entries(rawData)) {
        console.log(`    "${k}": ${Array.isArray(v) ? `Array(${v.length})` : typeof v}`);
      }
    }
    process.exit(1);
  }

  // Step 4: Convert to rows
  console.log('\nStep 4: Converting to spreadsheet rows...\n');
  const rows = rawPlayers.map(p => playerToRow(p, leagueInfos));
  console.log(`  Converted ${rows.length} player rows`);

  // Step 5: Export to Excel
  console.log('\nStep 5: Exporting to Excel...\n');
  const xlsxPath = path.join(__dirname, 'mpgstats-ligue1-2025.xlsx');
  exportToExcel(rows, xlsxPath);
  console.log(`  Excel file saved: ${xlsxPath}`);

  // Step 6: Validate
  validateData(rows);

  // Summary
  console.log('\n╔══════════════════════════════════════════════════════════╗');
  console.log('║                      SUMMARY                           ║');
  console.log('╚══════════════════════════════════════════════════════════╝');
  console.log(`  Source:         ${sourceEndpoint}`);
  console.log(`  Players:        ${rows.length}`);
  console.log(`  Excel file:     ${xlsxPath}`);
  console.log(`  Raw data:       raw-api-response.json`);
  const nonEmptyCols = Object.keys(rows[0] || {}).filter(col =>
    rows.some(r => r[col] !== '' && r[col] !== undefined && r[col] !== null)
  );
  console.log(`  Columns filled: ${nonEmptyCols.length}/${Object.keys(rows[0] || {}).length}`);
  console.log(`  Filled columns: ${nonEmptyCols.join(', ')}`);
}

main().catch(err => {
  console.error('Fatal error:', err);
  process.exit(1);
});
