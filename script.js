const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");

/* ======================================
   CONFIGURATION
====================================== */

const BASE_DIR = path.join(__dirname, "fichiers_de_base");

const DOMAIN_FILE = path.join(BASE_DIR, "domains.txt");

const SOURCE_FILES = [
  "Filtre_compact.xlsx",
  "Filtre_plante.xlsx",
  "Micro_station.xlsx"
].map(f => path.join(BASE_DIR, f));

const FILE_DOMAIN_MATCH = {
  "Filtre_compact": "filtres compacts",
  "Filtre_plante": "filtres plantes",
  "Micro_station": "microstations"
};

const MASTER_FILE = path.join(BASE_DIR, "master.xlsx");
const MASTER_OUTPUT = path.join(__dirname, "MASTER_ENRICHI.xlsx");

const MASTER_COLUMNS = [
  "REFERENCE",
  "PROP_CIVILITE",
  "PROP_NOM",
  "PROP_PRENOM",
  "PROP_NUM_RUE",
  "PROP_NOM_RUE",
  "PROP_VILLE",
  "PROP_CP",
  "OCCUPANT_CIVILITE",
  "OCCUPANT_NOM",
  "OCCUPANT_PRENOM",
  "AVIS_DERNIER_CONTROLE",
  "DATE_DERNIER_CONTROLE",
  "DENOMINATION_COM"
];

/* ======================================
   OUTILS
====================================== */

function normalize(str) {
  return String(str || "")
    .normalize("NFC")
    .replace(/\u00A0/g, " ")
    .trim()
    .toLowerCase();
}

function loadRows(file) {
  if (!fs.existsSync(file)) {
    throw new Error(`❌ Fichier introuvable : ${file}`);
  }
  const wb = XLSX.readFile(file);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sheet, { defval: "" });
}

/* ======================================
   ÉTAPE 1 : DOMAINES → OUTPUT_*.xlsx
====================================== */

function parseDomains() {
  try {
    return JSON.parse(fs.readFileSync(DOMAIN_FILE, "utf8"));
  } catch {
    throw new Error("❌ domains.txt n'est pas un JSON valide");
  }
}

function findDenominationColumn(rows) {
  const headers = Object.keys(rows[0] || {});
  return headers.find(h => normalize(h).includes("dénomination"));
}

function processSourceFile(file, domains) {
  const base = path.basename(file, ".xlsx");
  const domainName = FILE_DOMAIN_MATCH[base];

  if (!domainName || !domains[domainName]) {
    throw new Error(`❌ Domaine introuvable pour ${base}`);
  }

  const rows = loadRows(file);
  const denomKey = findDenominationColumn(rows);

  if (!denomKey) {
    throw new Error(`❌ Colonne Dénomination absente dans ${base}`);
  }

  let count = 0;

  rows.forEach(row => {
    const val = row[denomKey];
    if (val && domains[domainName][val]) {
      row[denomKey] = domains[domainName][val];
      count++;
    }
  });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, "DATA");

  const outFile = path.join(
    BASE_DIR,
    "output_" + path.basename(file)
  );

  XLSX.writeFile(wb, outFile);
  console.log(`✔ ${path.basename(outFile)} (${count} remplacements)`);
}

/* ======================================
   ÉTAPE 2 : OUTPUTS → MASTER
====================================== */

function buildDenominationMap(files) {
  const map = {};

  files.forEach(file => {
    const rows = loadRows(file);
    const denomKey = findDenominationColumn(rows);
    if (!denomKey) return;

    rows.forEach(r => {
      const ref = String(r["REFERENCE"]).trim();
      const denom = String(r[denomKey]).trim();
      if (ref && denom) map[ref] = denom;
    });
  });

  return map;
}

function enrichMaster(denomMap) {
  const rows = loadRows(MASTER_FILE);

  const enriched = rows.map(r => {
    const obj = {};
    MASTER_COLUMNS.forEach(c => {
      if (c === "DENOMINATION_COM") {
        obj[c] = denomMap[String(r["REFERENCE"]).trim()] || "";
      } else {
        obj[c] = r[c] ?? "";
      }
    });
    return obj;
  });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(enriched);
  XLSX.utils.book_append_sheet(wb, ws, "MASTER");

  XLSX.writeFile(wb, MASTER_OUTPUT);
}

/* ======================================
   MAIN
====================================== */

(function main() {
  try {
    console.log("▶ Traitement des fichiers métiers…");
    const domains = parseDomains();
    SOURCE_FILES.forEach(f => processSourceFile(f, domains));

    console.log("\n▶ Enrichissement du master…");
    const outputFiles = SOURCE_FILES.map(f =>
      path.join(BASE_DIR, "output_" + path.basename(f))
    );

    const denomMap = buildDenominationMap(outputFiles);
    enrichMaster(denomMap);

    console.log("\n✅ MASTER_ENRICHI.xlsx généré avec succès.");
  } catch (e) {
    console.error(e.message);
    process.exit(1);
  }
})();
