import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import pkg from 'xlsx';
const { readFile, utils, writeFile } = pkg;
import chalk from 'chalk';
import ora from 'ora';

// ─────────────────────────────────────────
//  Config
// ─────────────────────────────────────────

const FILES_DIR   = './files';
const OUTPUT_DIR  = './output';
const OUTPUT_FILE = 'customers_hashed.xlsx';

// Minimum similarity (0-100%) untuk dianggap fuzzy match
// Makin tinggi = makin ketat, makin rendah = makin longgar
const SIMILARITY_THRESHOLD = 85;

// ─────────────────────────────────────────
//  Helpers
// ─────────────────────────────────────────

function cleanText(val) {
  if (val === null || val === undefined) return '';
  return String(val)
    .trim()
    .replace(/[^\w\s@.\-,+()]/gu, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function md5(str) {
  return crypto.createHash('md5').update(str, 'utf8').digest('hex');
}

function makeCustomerID(phone, name) {
  return md5(`${phone}|${name}`);
}

// Levenshtein Distance
function levenshtein(a, b) {
  const m = a.length, n = b.length;
  const dp = Array.from({ length: m + 1 }, (_, i) =>
    Array.from({ length: n + 1 }, (_, j) => (i === 0 ? j : j === 0 ? i : 0))
  );
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      dp[i][j] = a[i-1] === b[j-1]
        ? dp[i-1][j-1]
        : 1 + Math.min(dp[i-1][j], dp[i][j-1], dp[i-1][j-1]);
    }
  }
  return dp[m][n];
}

// Similarity ratio 0-100%
function similarity(a, b) {
  if (a === '' && b === '') return 100;
  const maxLen = Math.max(a.length, b.length);
  if (maxLen === 0) return 100;
  return Math.round((1 - levenshtein(a, b) / maxLen) * 100);
}

// ─────────────────────────────────────────
//  Matching Logic
// ─────────────────────────────────────────

// Registry: customerID -> { phone, name }
const registry = new Map();

function resolveCustomer(rawPhone, rawName) {
  const phone = cleanText(rawPhone);
  const name  = cleanText(rawName);
  const exactID = makeCustomerID(phone, name);

  // Layer 1 — Exact match
  if (registry.has(exactID)) {
    return { customerID: exactID, matchType: 'EXACT', phoneSim: 100, nameSim: 100 };
  }

  // Layer 2 — Fuzzy match pakai similarity ratio
  let bestMatch = null;
  let bestScore = -1;

  for (const [regID, regData] of registry.entries()) {
    const phoneSim = similarity(phone, regData.phone);
    const nameSim  = similarity(name,  regData.name);

    // Keduanya harus di atas threshold
    if (phoneSim >= SIMILARITY_THRESHOLD && nameSim >= SIMILARITY_THRESHOLD) {
      const avgScore = (phoneSim + nameSim) / 2;
      if (avgScore > bestScore) {
        bestScore = avgScore;
        bestMatch = { regID, phoneSim, nameSim };
      }
    }
  }

  if (bestMatch) {
    return {
      customerID: bestMatch.regID,
      matchType:  'FUZZY',
      phoneSim:   bestMatch.phoneSim,
      nameSim:    bestMatch.nameSim,
    };
  }

  // Layer 3 — Customer baru
  registry.set(exactID, { phone, name });
  return { customerID: exactID, matchType: 'NEW', phoneSim: 100, nameSim: 100 };
}

// ─────────────────────────────────────────
//  Main
// ─────────────────────────────────────────

function main() {
  console.clear();
  console.log(chalk.cyan.bold('╔══════════════════════════════════════════╗'));
  console.log(chalk.cyan.bold('║       CUSTOMER ID HASHER  v2.0           ║'));
  console.log(chalk.cyan.bold('║   Exact + Fuzzy Matching (Similarity)    ║'));
  console.log(chalk.cyan.bold('╚══════════════════════════════════════════╝'));
  console.log();
  console.log(chalk.gray(`   Fuzzy threshold : ≥${SIMILARITY_THRESHOLD}% similarity (phone & name)`));
  console.log();

  if (!fs.existsSync(FILES_DIR)) {
    console.log(chalk.red(`❌ Folder "${FILES_DIR}" tidak ditemukan!`));
    process.exit(1);
  }

  const xlsxFiles = fs.readdirSync(FILES_DIR).filter(f => f.endsWith('.xlsx'));
  if (xlsxFiles.length === 0) {
    console.log(chalk.red(`❌ Tidak ada file .xlsx di "${FILES_DIR}"!`));
    process.exit(1);
  }

  console.log(chalk.yellow(`📁 Ditemukan ${xlsxFiles.length} file:`));
  xlsxFiles.forEach(f => console.log(chalk.gray(`   • ${f}`)));
  console.log();

  const allRows  = [];
  let totalFiles = 0;
  let exactCount = 0, fuzzyCount = 0, newCount = 0;

  for (const fname of xlsxFiles) {
    const spinner = ora(`Membaca ${chalk.bold(fname)}...`).start();
    try {
      const wb   = readFile(path.join(FILES_DIR, fname));
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const rows = utils.sheet_to_json(ws);

      const REQUIRED = ['CustomerPhoneNumber', 'CustomerDisplayName'];
      const missing  = REQUIRED.filter(c => !(c in (rows[0] || {})));
      if (missing.length > 0) throw new Error(`Kolom tidak ada: ${missing.join(', ')}`);

      const processed = rows.map(row => {
        const { customerID, matchType, phoneSim, nameSim } = resolveCustomer(
          row['CustomerPhoneNumber'],
          row['CustomerDisplayName']
        );

        if (matchType === 'EXACT') exactCount++;
        else if (matchType === 'FUZZY') fuzzyCount++;
        else newCount++;

        return {
          CustomerID:      customerID,
          MatchType:       matchType,
          PhoneSimilarity: matchType === 'FUZZY' ? `${phoneSim}%` : '-',
          NameSimilarity:  matchType === 'FUZZY' ? `${nameSim}%`  : '-',
          SourceFile:      fname,
          ...row,
        };
      });

      allRows.push(...processed);
      totalFiles++;
      spinner.succeed(chalk.green(`${fname}`) + chalk.gray(` → ${rows.length} baris`));
    } catch (err) {
      spinner.fail(chalk.red(`${fname} gagal: ${err.message}`));
    }
  }

  if (allRows.length === 0) {
    console.log(chalk.red('\n❌ Tidak ada data yang berhasil dibaca!'));
    process.exit(1);
  }

  // Tulis output
  console.log();
  const spinner = ora(`Menyimpan ke ${OUTPUT_FILE}...`).start();
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  const outPath = path.join(OUTPUT_DIR, OUTPUT_FILE);
  const newWb = utils.book_new();
  utils.book_append_sheet(newWb, utils.json_to_sheet(allRows), 'Customer Data');
  writeFile(newWb, outPath);
  spinner.succeed(chalk.green(`Tersimpan: ${outPath}`));

  console.log();
  console.log(chalk.cyan.bold('─────────────────────────────────────────'));
  console.log(chalk.white.bold('📊 Ringkasan:'));
  console.log(chalk.gray(`   File diproses      : ${totalFiles} file`));
  console.log(chalk.gray(`   Total baris        : ${allRows.length}`));
  console.log(chalk.gray(`   Unique CustomerID  : ${registry.size}`));
  console.log(chalk.green(`   ✅ EXACT match     : ${exactCount}`));
  console.log(chalk.yellow(`   🔍 FUZZY match     : ${fuzzyCount} ${fuzzyCount > 0 ? '← perlu review manual' : ''}`));
  console.log(chalk.blue(`   🆕 NEW customer    : ${newCount}`));
  console.log(chalk.gray(`   Output             : ${path.resolve(outPath)}`));
  console.log(chalk.cyan.bold('─────────────────────────────────────────'));
  console.log();

  if (fuzzyCount > 0) {
    console.log(chalk.yellow(`⚠️  Filter kolom MatchType = "FUZZY" di Excel untuk review manual.`));
    console.log();
  }
}

main();
