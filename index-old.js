import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import pkg from 'xlsx';
const { readFile, utils, writeFile } = pkg;
import chalk from 'chalk';
import ora from 'ora';

// ─────────────────────────────────────────
//  Config — relative path, gak perlu ubah
// ─────────────────────────────────────────

const FILES_DIR  = './files';
const OUTPUT_DIR = './output';
const OUTPUT_FILE = 'customers_hashed.xlsx';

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

function makeCustomerID(phone, name, address) {
  const raw = `${cleanText(phone)}|${cleanText(name)}|${cleanText(address)}`;
  return md5(raw);
}

// ─────────────────────────────────────────
//  Main
// ─────────────────────────────────────────

function main() {
  console.clear();
  console.log(chalk.cyan.bold('╔══════════════════════════════════════════╗'));
  console.log(chalk.cyan.bold('║       CUSTOMER ID HASHER  v1.0           ║'));
  console.log(chalk.cyan.bold('║   MD5 Hash dari data Sales Excel         ║'));
  console.log(chalk.cyan.bold('╚══════════════════════════════════════════╝'));
  console.log();

  // Cek folder files/
  if (!fs.existsSync(FILES_DIR)) {
    console.log(chalk.red(`❌ Folder "${FILES_DIR}" tidak ditemukan!`));
    console.log(chalk.gray(`   Buat folder "files" dan taruh file .xlsx di dalamnya.`));
    process.exit(1);
  }

  const xlsxFiles = fs.readdirSync(FILES_DIR).filter(f => f.endsWith('.xlsx'));
  if (xlsxFiles.length === 0) {
    console.log(chalk.red(`❌ Tidak ada file .xlsx di folder "${FILES_DIR}"!`));
    process.exit(1);
  }

  console.log(chalk.yellow(`📁 Ditemukan ${xlsxFiles.length} file di ${FILES_DIR}:`));
  xlsxFiles.forEach(f => console.log(chalk.gray(`   • ${f}`)));
  console.log();

  // Baca & gabung semua file
  const allRows = [];
  let totalFiles = 0;

  for (const fname of xlsxFiles) {
    const spinner = ora(`Membaca ${chalk.bold(fname)}...`).start();
    try {
      const fpath = path.join(FILES_DIR, fname);
      const wb = readFile(fpath);
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = utils.sheet_to_json(ws);

      const REQUIRED = ['CustomerPhoneNumber', 'CustomerDisplayName', 'BillingAddress'];
      const missing = REQUIRED.filter(c => !(c in (rows[0] || {})));
      if (missing.length > 0) throw new Error(`Kolom tidak ada: ${missing.join(', ')}`);

      const processed = rows.map(row => ({
        CustomerID: makeCustomerID(
          row['CustomerPhoneNumber'],
          row['CustomerDisplayName'],
          row['BillingAddress']
        ),
        SourceFile: fname,
        ...row,
      }));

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
  const spinner = ora(`Menyimpan hasil ke ${OUTPUT_FILE}...`).start();

  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  const outPath = path.join(OUTPUT_DIR, OUTPUT_FILE);

  const newWb = utils.book_new();
  const newWs = utils.json_to_sheet(allRows);
  utils.book_append_sheet(newWb, newWs, 'Customer Data');
  writeFile(newWb, outPath);

  spinner.succeed(chalk.green(`Tersimpan: ${outPath}`));

  console.log();
  console.log(chalk.cyan.bold('─────────────────────────────────────────'));
  console.log(chalk.white.bold('📊 Ringkasan:'));
  console.log(chalk.gray(`   File diproses  : ${totalFiles} file`));
  console.log(chalk.gray(`   Total baris    : ${allRows.length}`));
  console.log(chalk.gray(`   Unique Customer: ${new Set(allRows.map(r => r.CustomerID)).size}`));
  console.log(chalk.gray(`   Output         : ${path.resolve(outPath)}`));
  console.log(chalk.cyan.bold('─────────────────────────────────────────'));
  console.log();
}

main();
