#!/usr/bin/env node
/**
 * recon.js — Reconnaissance script for MPGStats API endpoints
 *
 * Strategy:
 *  1) Probe known API endpoints directly (no browser needed for JSON APIs)
 *  2) If Puppeteer is available, also intercept network requests from the SPA
 *  3) Save all responses for analysis
 *
 * Discovered endpoints (from mpg-coach-bot source code):
 *  - https://backend.mpgstats.fr/builds.json          → league refresh timestamps
 *  - https://backend.mpgstats.fr/leagues/Ligue-1_v2.json → all player data
 *
 * JSON field mapping (abbreviated keys):
 *  Player: f=firstName, n=lastName, fp=position, r=price, s=stats, p=performances, a=auction
 *  Stats:  a=average, g=goals, n=matchs, Oa/Og/On=old season, p=daily stats
 *  StatsDay: n=average, g=goals
 *  Championship: p=players, bD=date, mL=infos
 *  Infos: cN=name, i=id, aS=annualStats, lS=lastStats
 */

const fs = require('fs');
const path = require('path');

const ENDPOINTS = [
  // Primary — discovered from mpg-coach-bot source code
  { url: 'https://backend.mpgstats.fr/builds.json', label: 'Backend builds (refresh timestamps)' },
  { url: 'https://backend.mpgstats.fr/leagues/Ligue-1_v2.json', label: 'Backend Ligue-1 v2 (MAIN DATA)' },

  // Variants of the backend
  { url: 'https://backend.mpgstats.fr/leagues/Ligue-1.json', label: 'Backend Ligue-1 v1' },
  { url: 'https://backend.mpgstats.fr/leagues/Ligue-1_v3.json', label: 'Backend Ligue-1 v3' },

  // Old known APIs
  { url: 'https://api.mlnstats.com/leagues/Ligue-1', label: 'mlnstats Ligue-1' },
  { url: 'https://api.mlnstats.com/builds', label: 'mlnstats builds' },
  { url: 'https://www.mpgstats.fr/json/customteam.json/Ligue-1', label: 'Old mpgstats JSON' },

  // mlnstats.com (new brand)
  { url: 'https://backend.mlnstats.com/builds.json', label: 'mlnstats backend builds' },
  { url: 'https://backend.mlnstats.com/leagues/Ligue-1_v2.json', label: 'mlnstats backend Ligue-1 v2' },

  // Data portal
  { url: 'https://data.mpg.football/api/players', label: 'MPG Data portal players' },

  // Player-specific page (for structure analysis)
  { url: 'https://www.mpgstats.fr/player/22/Florian-Thauvin', label: 'Thauvin player page (HTML)' },
];

const USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36';

async function probeEndpoint(entry, index) {
  const { url, label } = entry;
  try {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 20000);

    const res = await fetch(url, {
      headers: {
        'User-Agent': USER_AGENT,
        'Accept': 'application/json, text/html, */*',
        'Accept-Language': 'fr-FR,fr;q=0.9,en;q=0.8',
        'Referer': 'https://www.mpgstats.fr/',
        'Origin': 'https://www.mpgstats.fr',
      },
      signal: controller.signal,
      redirect: 'follow',
    });
    clearTimeout(timeout);

    const contentType = res.headers.get('content-type') || '';
    const text = await res.text();
    const isJson = contentType.includes('json') || (text.startsWith('{') || text.startsWith('['));
    const isHtml = contentType.includes('html');

    const ext = isJson ? 'json' : isHtml ? 'html' : 'txt';
    const filename = `recon-api-${index}.${ext}`;
    fs.writeFileSync(path.join(__dirname, filename), text);

    // Analyze JSON for player data indicators
    let playerDataIndicators = [];
    if (isJson && text.length > 100) {
      try {
        const sample = text.substring(0, 5000);
        if (sample.includes('"n"') || sample.includes('"f"')) playerDataIndicators.push('name fields');
        if (sample.includes('"g"')) playerDataIndicators.push('goals');
        if (sample.includes('"a"')) playerDataIndicators.push('average/auction');
        if (sample.includes('"fp"')) playerDataIndicators.push('position');
        if (sample.includes('"r"')) playerDataIndicators.push('price');
        if (sample.includes('"p"')) playerDataIndicators.push('players/performances');
        if (sample.includes('"mL"')) playerDataIndicators.push('league infos');
        if (sample.includes('"bD"')) playerDataIndicators.push('build date');
      } catch (e) { /* ignore parse errors */ }
    }

    return {
      url,
      label,
      status: res.status,
      contentType,
      size: text.length,
      isJson,
      isHtml,
      filename,
      playerDataIndicators,
      preview: text.substring(0, 500),
    };
  } catch (err) {
    return { url, label, error: err.message, status: null };
  }
}

async function main() {
  console.log('╔══════════════════════════════════════════════════════════╗');
  console.log('║          MPGStats API Reconnaissance Script            ║');
  console.log('╚══════════════════════════════════════════════════════════╝\n');

  console.log(`Probing ${ENDPOINTS.length} endpoints...\n`);

  const results = [];
  // Probe in batches of 3 to be polite
  for (let i = 0; i < ENDPOINTS.length; i += 3) {
    const batch = ENDPOINTS.slice(i, i + 3);
    const batchResults = await Promise.all(
      batch.map((entry, j) => probeEndpoint(entry, i + j))
    );
    results.push(...batchResults);
    // Small delay between batches
    if (i + 3 < ENDPOINTS.length) {
      await new Promise(r => setTimeout(r, 500));
    }
  }

  // Summary
  console.log('\n╔══════════════════════════════════════════════════════════╗');
  console.log('║                    RESULTS SUMMARY                     ║');
  console.log('╚══════════════════════════════════════════════════════════╝\n');

  const successful = results.filter(r => r.status && r.status >= 200 && r.status < 400);
  const jsonOK = results.filter(r => r.isJson && r.status === 200);
  const failed = results.filter(r => r.error || (r.status && r.status >= 400));

  console.log(`  Total probed:      ${results.length}`);
  console.log(`  Successful (2xx):  ${successful.length}`);
  console.log(`  JSON (200):        ${jsonOK.length}`);
  console.log(`  Failed/Error:      ${failed.length}`);

  console.log('\n--- Detailed Results ---\n');
  for (const r of results) {
    const status = r.error ? 'ERROR' : r.status;
    const info = r.error || `${r.contentType} — ${r.size} bytes → ${r.filename}`;
    const indicators = r.playerDataIndicators?.length
      ? ` [DATA: ${r.playerDataIndicators.join(', ')}]`
      : '';
    console.log(`  [${status}] ${r.label}`);
    console.log(`         ${r.url}`);
    console.log(`         ${info}${indicators}\n`);
  }

  // Highlight best candidate for player data
  const bestCandidate = jsonOK.find(r => r.playerDataIndicators?.length >= 3);
  if (bestCandidate) {
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    console.log(`★ BEST CANDIDATE FOR PLAYER DATA:`);
    console.log(`  URL: ${bestCandidate.url}`);
    console.log(`  Size: ${bestCandidate.size} bytes`);
    console.log(`  Indicators: ${bestCandidate.playerDataIndicators.join(', ')}`);
    console.log(`  File: ${bestCandidate.filename}`);
    console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
  }

  fs.writeFileSync(
    path.join(__dirname, 'recon-summary.json'),
    JSON.stringify(results, null, 2)
  );
  console.log('\nFull summary saved to recon-summary.json');
}

main().catch(console.error);
