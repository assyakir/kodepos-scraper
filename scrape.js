const XLSX = require("xlsx");
const path = require("path");
const fs = require("fs");

const OUTPUT_DIR = path.join(__dirname, "output");
const OUTPUT_FILE = path.join(OUTPUT_DIR, "DKI_Jakarta_Kode_Pos_2026.xlsx");
const API_BASE = "https://carikodepos.id/api/postal-codes";
const MAX_CONCURRENT = 10;
const PAGE_LIMIT = 100;
const PROVINCE_FILTER = "provinceId=cmc3dhj4s000n108tfxe7em8w";

const allData = [];

function determineCityType(cityName) {
  const name = cityName.toLowerCase().trim();

  if (name.startsWith("kota adm.") || name.startsWith("kota administrasi")) {
    return "Kota Administrasi";
  }

  if (name.startsWith("kota ")) {
    return "Kota";
  }

  return "Kabupaten";
}

function ensureOutputDir() {
  if (!fs.existsSync(OUTPUT_DIR)) {
    fs.mkdirSync(OUTPUT_DIR, { recursive: true });
    console.log(`Created output directory: ${OUTPUT_DIR}`);
  }
}

async function fetchPage(page) {
  const url = `${API_BASE}?limit=${PAGE_LIMIT}&page=${page}&${PROVINCE_FILTER}`;
  const resp = await fetch(url, {
    headers: { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36" },
  });
  if (!resp.ok) throw new Error(`HTTP ${resp.status} for page ${page}`);
  const json = await resp.json();
  return json.data;
}

async function scrape() {
  const first = await fetchPage(1);
  const totalPages = first.pagination.totalPages;
  const totalRecords = first.pagination.total;
  console.log(`Total pages: ${totalPages}, Total records: ${totalRecords}`);

  for (const pc of first.postalCodes) {
    allData.push({
      Provinsi: pc.province.name,
      "Kota/Kabupaten": pc.city.name,
      "Tipe Wilayah": determineCityType(pc.city.name),
      Kecamatan: pc.district.name,
      "Kelurahan/Desa": pc.village.name,
      "Kode Pos": pc.code,
    });
  }

  let completed = 1;
  const queue = [];
  for (let page = 2; page <= totalPages; page++) {
    queue.push(page);
  }

  while (queue.length > 0) {
    const batch = queue.splice(0, MAX_CONCURRENT);
    const results = await Promise.allSettled(batch.map((p) => fetchPage(p)));

    for (let i = 0; i < results.length; i++) {
      const r = results[i];
      if (r.status === "fulfilled") {
        const data = r.value;
        for (const pc of data.postalCodes) {
          allData.push({
            Provinsi: pc.province.name,
            "Kota/Kabupaten": pc.city.name,
            "Tipe Wilayah": determineCityType(pc.city.name),
            Kecamatan: pc.district.name,
            "Kelurahan/Desa": pc.village.name,
            "Kode Pos": pc.code,
          });
        }
        completed++;
        if (completed % 50 === 0 || completed === totalPages) {
          console.log(`Progress: ${completed}/${totalPages} pages (${allData.length} records)`);
        }
      } else {
        console.error(`Failed page ${batch[i]}: ${r.reason?.message || r.reason}`);
      }
    }
  }
}

function exportExcel(data) {
  const workbook = XLSX.utils.book_new();

  const sorted = [...data].sort((a, b) => {
    if (a.Provinsi !== b.Provinsi) return a.Provinsi.localeCompare(b.Provinsi);
    if (a["Kota/Kabupaten"] !== b["Kota/Kabupaten"]) return a["Kota/Kabupaten"].localeCompare(b["Kota/Kabupaten"]);
    if (a.Kecamatan !== b.Kecamatan) return a.Kecamatan.localeCompare(b.Kecamatan);
    return a["Kelurahan/Desa"].localeCompare(b["Kelurahan/Desa"]);
  });

  const sheet = XLSX.utils.json_to_sheet(sorted);

  sheet["!cols"] = [
    { wch: 22 },
    { wch: 25 },
    { wch: 18 },
    { wch: 25 },
    { wch: 30 },
    { wch: 10 },
  ];

  XLSX.utils.book_append_sheet(workbook, sheet, "MASTER_ALL");
  XLSX.writeFile(workbook, OUTPUT_FILE);
  console.log(`\nExcel saved: ${OUTPUT_FILE}`);
}

async function main() {
  console.log("=== Scraper Kode Pos DKI Jakarta ===");
  console.log("Source: https://carikodepos.id/\n");

  ensureOutputDir();

  const startTime = Date.now();

  await scrape();

  const elapsed = ((Date.now() - startTime) / 1000 / 60).toFixed(1);
  console.log(`\nFetching completed in ${elapsed} minutes`);
  console.log(`Total entries collected: ${allData.length}`);

  if (allData.length > 0) {
    exportExcel(allData);
  } else {
    console.log("No data collected, skipping Excel export.");
  }

  console.log("\nDone!");
}

main().catch((err) => {
  console.error("Fatal error:", err);
  process.exit(1);
});
