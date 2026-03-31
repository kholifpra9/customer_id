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

// Threshold kalau phone & name keduanya mirip tapi tidak 100%
const THRESHOLD_BOTH = 95;
// Threshold name saja — berlaku kalau phone 100% sama
const THRESHOLD_NAME_IF_PHONE_EXACT = 75;

// ─────────────────────────────────────────
//  Helpers
// ─────────────────────────────────────────

// Untuk hashing — * dipertahankan karena bagian dari blur TikTok
function cleanText(val) {
  if (val === null || val === undefined) return '';
  return String(val)
    .trim()
    .replace(/[^\w\s@.\-,+()*]/gu, '')
    .replace(/\s+/g, ' ')
    .trim();
}

// Untuk matching — tiap * jadi # satu-satu (panjang tetap!)
function normalizeForMatch(val) {
  return cleanText(val)
    .replace(/\*/g, '#')   // ← tiap * → # (bukan \*+ greedy)
    .toLowerCase();
}

function md5(str) {
  return crypto.createHash('md5').update(str, 'utf8').digest('hex');
}

function makeCustomerID(phone, name) {
  return md5(`${cleanText(phone)}|${cleanText(name)}`);
}

function levenshtein(a, b) {
  const m = a.length, n = b.length;
  const dp = Array.from({ length: m + 1 }, (_, i) =>
    Array.from({ length: n + 1 }, (_, j) => (i === 0 ? j : j === 0 ? i : 0))
  );
  for (let i = 1; i <= m; i++)
    for (let j = 1; j <= n; j++)
      dp[i][j] = a[i-1] === b[j-1]
        ? dp[i-1][j-1]
        : 1 + Math.min(dp[i-1][j], dp[i][j-1], dp[i-1][j-1]);
  return dp[m][n];
}

function similarity(a, b) {
  if (a === '' && b === '') return 100;
  const maxLen = Math.max(a.length, b.length);
  if (maxLen === 0) return 100;
  return Math.round((1 - levenshtein(a, b) / maxLen) * 100);
}

// ─────────────────────────────────────────
//  Unmasked Char Helpers
// ─────────────────────────────────────────

/**
 * Ekstrak karakter yang tidak ter-mask (bukan *, #, atau spasi).
 * Contoh: "m######a" → "ma", "t###a" → "ta"
 */
function unmaskedChars(str) {
  return str.replace(/[*#\s]/g, '').toLowerCase();
}

/**
 * Cek kompatibilitas dua nama berdasarkan unmasked chars PER KATA.
 *
 * Untuk setiap kata yang berpasangan:
 *   - Panjang kata harus sama persis (tiap * = 1 char asli)
 *   - Kalau salah satu kata fully masked → skip kata itu
 *   - First unmasked char harus sama
 *   - Last unmasked char harus sama (kalau keduanya punya >1 visible char)
 *
 * Contoh:
 *   "b### s######o" vs "b### t######o"
 *   → kata 1: ua="b", ub="b" → first b=b ✅
 *   → kata 2: ua="so", ub="to" → first s≠t → false (reject) ✅
 *
 *   "r######a" vs "r#######"
 *   → panjang 8=8 ✅, ua="ra", ub="r" → first r=r ✅, ub.length=1 → skip last ✅ → true
 *
 *   "r######" vs "r######a"
 *   → panjang 7≠8 → false (reject) ✅
 */
function unmaskedCompatible(a, b) {
  const wordsA = a.split(/\s+/).filter(Boolean);
  const wordsB = b.split(/\s+/).filter(Boolean);
  const len = Math.min(wordsA.length, wordsB.length);

  for (let i = 0; i < len; i++) {
    const wa = wordsA[i];
    const wb = wordsB[i];
    const ua = unmaskedChars(wa);
    const ub = unmaskedChars(wb);

    // Panjang kata harus sama persis — tiap * = 1 karakter asli (TikTok blur exact length)
    if (wa.length !== wb.length) return false;

    // Kata fully masked di salah satu sisi → tidak bisa disimpulkan → skip kata ini
    if (ua.length === 0 || ub.length === 0) continue;

    // First unmasked char per kata harus sama
    if (ua[0] !== ub[0]) return false;

    // Last unmasked char per kata harus sama (kalau keduanya punya >1 char visible)
    if (ua.length > 1 && ub.length > 1) {
      if (ua[ua.length - 1] !== ub[ub.length - 1]) return false;
    }
  }

  return true;
}

/**
 * Cek apakah match ini ambiguous — yaitu salah satu nama punya kata
 * yang last char-nya tidak kelihatan (hanya 1 visible char atau fully masked).
 * Dipakai untuk flag NEW_AMBIGUOUS (restrictive: tidak di-merge).
 */
function isAmbiguous(aNorm, bNorm) {
  const wordsA = aNorm.split(/\s+/).filter(Boolean);
  const wordsB = bNorm.split(/\s+/).filter(Boolean);
  const len = Math.min(wordsA.length, wordsB.length);

  for (let i = 0; i < len; i++) {
    const ua = unmaskedChars(wordsA[i]);
    const ub = unmaskedChars(wordsB[i]);

    // Salah satu kata fully masked → ambiguous
    if (ua.length === 0 || ub.length === 0) return true;

    // Salah satu hanya punya 1 visible char (last char tidak kelihatan) → ambiguous
    if (ua.length === 1 || ub.length === 1) return true;
  }

  return false;
}

// ─────────────────────────────────────────
//  Matching Logic
// ─────────────────────────────────────────

// Registry: customerID -> { phone, name, phoneNorm, nameNorm }
const registry = new Map();

function resolveCustomer(rawPhone, rawName) {
  const phone     = cleanText(rawPhone);
  const name      = cleanText(rawName);
  const phoneNorm = normalizeForMatch(rawPhone);
  const nameNorm  = normalizeForMatch(rawName);
  const exactID   = makeCustomerID(phone, name);

  // Guard: kalau phone ATAU name kosong → langsung NEW, skip fuzzy
  // Data tidak cukup untuk matching yang reliable
  if (phone === '' || name === '') {
    if (!registry.has(exactID)) {
      registry.set(exactID, { phone, name, phoneNorm, nameNorm });
    }
    return { customerID: exactID, matchType: 'NEW', phoneSim: 0, nameSim: 0 };
  }

  // Layer 1 — Exact match
  if (registry.has(exactID)) {
    return { customerID: exactID, matchType: 'EXACT', phoneSim: 100, nameSim: 100 };
  }

  // Layer 2 — Fuzzy match dengan adaptive threshold + unmasked char guard per kata
  let bestMatch = null;
  let bestScore = -1;

  for (const [regID, regData] of registry.entries()) {
    // Guard per kata: panjang kata + first/last unmasked char harus compatible
    if (!unmaskedCompatible(nameNorm, regData.nameNorm)) continue;

    const phoneSim = similarity(phoneNorm, regData.phoneNorm);
    const nameSim  = similarity(nameNorm,  regData.nameNorm);

    // Adaptive threshold:
    // - Phone 100% sama → name threshold lebih longgar (75%)
    // - Selain itu kedua-duanya harus ≥ 95%
    const phoneExact  = phoneSim === 100;
    const nameThresh  = phoneExact ? THRESHOLD_NAME_IF_PHONE_EXACT : THRESHOLD_BOTH;
    const phoneThresh = THRESHOLD_BOTH;

    if (phoneSim >= phoneThresh && nameSim >= nameThresh) {
      const avgScore = (phoneSim + nameSim) / 2;
      if (avgScore > bestScore) {
        bestScore = avgScore;
        bestMatch = { regID, phoneSim, nameSim, regNameNorm: regData.nameNorm };
      }
    }
  }

  if (bestMatch) {
    const ambiguous = isAmbiguous(nameNorm, bestMatch.regNameNorm);

    // Restrictive: kalau ambiguous → jangan merge, isolasi sebagai NEW_AMBIGUOUS
    // Alasan: lebih baik over-count customer daripada salah assign ID
    if (ambiguous) {
      registry.set(exactID, { phone, name, phoneNorm, nameNorm });
      return { customerID: exactID, matchType: 'NEW_AMBIGUOUS', phoneSim: bestMatch.phoneSim, nameSim: bestMatch.nameSim };
    }

    return {
      customerID: bestMatch.regID,
      matchType:  'FUZZY',
      phoneSim:   bestMatch.phoneSim,
      nameSim:    bestMatch.nameSim,
    };
  }

  // Layer 3 — Customer baru
  registry.set(exactID, { phone, name, phoneNorm, nameNorm });
  return { customerID: exactID, matchType: 'NEW', phoneSim: 100, nameSim: 100 };
}

// ─────────────────────────────────────────
//  Main
// ─────────────────────────────────────────

function main() {
  console.clear();
  console.log(chalk.cyan.bold('╔══════════════════════════════════════════╗'));
  console.log(chalk.cyan.bold('║       CUSTOMER ID HASHER  v2.5           ║'));
  console.log(chalk.cyan.bold('║  Exact + Fuzzy + Per-Kata Unmasked Guard ║'));
  console.log(chalk.cyan.bold('╚══════════════════════════════════════════╝'));
  console.log();
  console.log(chalk.gray(`   Threshold normal      : phone ≥${THRESHOLD_BOTH}% & name ≥${THRESHOLD_BOTH}%`));
  console.log(chalk.gray(`   Threshold adaptive    : phone =100% → name ≥${THRESHOLD_NAME_IF_PHONE_EXACT}%`));
  console.log(chalk.gray(`   Unmasked guard        : panjang kata + first+last char per kata harus sama`));
  console.log(chalk.gray(`   Restrictive ambiguous : NEW_AMBIGUOUS → isolasi, tidak di-merge`));
  console.log(chalk.gray(`   Empty guard           : phone/name kosong → langsung NEW, skip fuzzy`));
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

  const allRows    = [];
  let totalFiles   = 0;
  let exactCount   = 0;
  let fuzzyCount   = 0;
  let newAmbigCount = 0;
  let newCount     = 0;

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

        if      (matchType === 'EXACT')         exactCount++;
        else if (matchType === 'FUZZY')         fuzzyCount++;
        else if (matchType === 'NEW_AMBIGUOUS') newAmbigCount++;
        else                                    newCount++;

        const showSim = matchType === 'FUZZY' || matchType === 'NEW_AMBIGUOUS';
        return {
          CustomerID:      customerID,
          MatchType:       matchType,
          PhoneSimilarity: showSim ? `${phoneSim}%` : '-',
          NameSimilarity:  showSim ? `${nameSim}%`  : '-',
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
  console.log(chalk.gray(`   File diproses         : ${totalFiles} file`));
  console.log(chalk.gray(`   Total baris           : ${allRows.length}`));
  console.log(chalk.gray(`   Unique CustomerID     : ${registry.size}`));
  console.log(chalk.green(`   ✅ EXACT              : ${exactCount}`));
  console.log(chalk.yellow(`   🔍 FUZZY              : ${fuzzyCount}${fuzzyCount > 0 ? ' ← review manual' : ''}`));
  console.log(chalk.magenta(`   ⚠️  NEW_AMBIGUOUS     : ${newAmbigCount}${newAmbigCount > 0 ? ' ← prioritas review!' : ''}`));
  console.log(chalk.blue(`   🆕 NEW               : ${newCount}`));
  console.log(chalk.gray(`   Output                : ${path.resolve(outPath)}`));
  console.log(chalk.cyan.bold('─────────────────────────────────────────'));
  console.log();

  if (newAmbigCount > 0) {
    console.log(chalk.magenta(`⚠️  NEW_AMBIGUOUS: ada kandidat mirip tapi last char tidak kelihatan → isolasi.`));
    console.log(chalk.magenta(`   Filter MatchType = "NEW_AMBIGUOUS" untuk review prioritas.`));
    console.log();
  }
  if (fuzzyCount > 0) {
    console.log(chalk.yellow(`🔍 Filter MatchType = "FUZZY" untuk review manual biasa.`));
    console.log();
  }
}

main();