const chokidar = require("chokidar");
const ExcelJS = require("exceljs");
const path = require("path");
const fs = require("fs");
const pool = require("./db");

const LOG_FOLDER = path.join(__dirname, "logs");

if (!fs.existsSync(LOG_FOLDER)) fs.mkdirSync(LOG_FOLDER);

function writeLog(message) {
  const now = new Date();
  const timestamp = now.toISOString().replace("T", " ").substring(0, 19);
  const logDate = now.toISOString().substring(0, 10);
  const logFile = path.join(LOG_FOLDER, `${logDate}.log`);
  const line = `[${timestamp}] ${message}\n`;
  fs.appendFileSync(logFile, line);
  console.log(line.trim());
}

async function processFile(filePath, ARCHIVE_FOLDER) {
  const fileName = path.basename(filePath);

  if (fileName.startsWith("~$")) return;

  await new Promise((r) => setTimeout(r, 1500));

  writeLog(`Memproses file: ${fileName}`);

  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.readFile(filePath);
  } catch (err) {
    writeLog(`GAGAL membaca file ${fileName}: ${err.message}`);
    return;
  }

  const worksheet = workbook.getWorksheet(1);

  // ✅ Tambahkan ini
if (!worksheet) {
  writeLog(`File ${fileName} tidak memiliki worksheet, dilewati.`);
  return;
}


  const rows = [];

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;

    const siswa         = row.getCell(1).text?.trim() || null;
    const sekolah       = row.getCell(2).text?.trim() || null;
    const kelas         = row.getCell(3).text?.trim() || null;
    const kode_sekolah  = row.getCell(4).text?.trim() || null;
    const nisn          = row.getCell(5).text?.trim() || null;
    const tempat_lahir  = row.getCell(6).text?.trim() || null;
    const tanggal_lahir = row.getCell(7).value ? new Date(row.getCell(7).value) : null;
    const alamat        = row.getCell(8).text?.trim() || null;
    const wali          = row.getCell(9).text?.trim() || null;

    if (!siswa && !nisn) return;

    rows.push([siswa, sekolah, kelas, kode_sekolah, nisn, tempat_lahir, tanggal_lahir, alamat, wali]);
  });

  if (rows.length === 0) {
    writeLog(`File ${fileName} tidak memiliki data, dilewati.`);
    return;
  }

  const conn = await pool.getConnection();
  try {
    const sql = `INSERT INTO app_siswa (siswa, sekolah, kelas, kode_sekolah, nisn, tempat_lahir, tanggal_lahir, alamat, wali) VALUES ?`;
    const [result] = await conn.query(sql, [rows]);
    writeLog(`Berhasil insert ${result.affectedRows} baris dari ${fileName}`);
  } catch (err) {
    writeLog(`GAGAL insert ke database dari ${fileName}: ${err.message}`);
    conn.release();
    return;
  }
  conn.release();

  try {
    fs.renameSync(filePath, path.join(ARCHIVE_FOLDER, fileName));
    writeLog(`File ${fileName} dipindahkan ke archive.`);
  } catch (err) {
    writeLog(`GAGAL memindahkan ${fileName}: ${err.message}`);
  }
}


async function start() {
  const conn = await pool.getConnection();
  const [rows] = await conn.query("SELECT key_name, value FROM app_parameter");
  conn.release();

  const params = {};
  rows.forEach(r => params[r.key_name] = r.value);

  const SOURCE_FOLDER = params["source_folder"];
  const ARCHIVE_FOLDER = params["archive_folder"];

  if (!SOURCE_FOLDER || !ARCHIVE_FOLDER) {
    console.error("Parameter source_folder atau archive_folder tidak ditemukan di database.");
    process.exit(1);
  }

  // ... sisa kode watcher di sini (pakai SOURCE_FOLDER dan ARCHIVE_FOLDER dari DB)
  
        const watcher = chokidar.watch(SOURCE_FOLDER, {
        persistent: true,
        awaitWriteFinish: {
            stabilityThreshold: 2000,
            pollInterval: 500,
        },
        });

        writeLog("=== Excel Watcher dimulai ===");
        writeLog(`Memantau folder: ${SOURCE_FOLDER}`);

        watcher.on("add", (filePath) => {
        if (filePath.endsWith(".xlsx") || filePath.endsWith(".xls")) {
            processFile(filePath, ARCHIVE_FOLDER);
        }
        });

        watcher.on("error", (err) => writeLog(`Watcher error: ${err}`));


}

start();