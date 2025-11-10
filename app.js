import express from "express";
import multer from "multer";
import csv from "csv-parser";
import XLSX from "xlsx";
import archiver from "archiver";
import fs from "fs-extra";
import path from "path";

const app = express();
const memoryUpload = multer({ storage: multer.memoryStorage() });

app.use(express.static("public"));
app.use(express.urlencoded({ extended: true }));

async function readCSV(filePath) {
  const rows = [];
  return new Promise((resolve, reject) => {
    fs.createReadStream(filePath)
      .pipe(csv())
      .on("data", row => rows.push(row))
      .on("end", () => resolve(rows))
      .on("error", reject);
  });
}

async function readExcel(filePath) {
  const workbook = XLSX.readFile(filePath);
  const sheetName = workbook.SheetNames[0];
  return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
}

// Step 1: Upload CSV/Excel
const upload = multer({ dest: "uploads/" });
app.post("/upload", upload.single("dataFile"), async (req, res) => {
  try {
    const filePath = req.file.path;
    let data = [];

    if (req.file.originalname.endsWith(".csv")) data = await readCSV(filePath);
    else data = await readExcel(filePath);

    const columns = Object.keys(data[0] || {});
    res.json({ columns, filePath });
  } catch (err) {
    res.status(500).json({ message: "Error: " + err.message });
  }
});

// Step 2: Process images
app.post("/process", memoryUpload.array("images"), async (req, res) => {
  try {
    const { matchCol, renameCol, groupCol, filePath } = req.body;
    if (!req.files || req.files.length === 0) return res.status(400).send("No images uploaded");

    let data = [];
    if (filePath.endsWith(".csv")) data = await readCSV(filePath);
    else data = await readExcel(filePath);

    res.setHeader("Content-Type", "application/zip");
    res.setHeader("Content-Disposition", 'attachment; filename="matched_images.zip"');
    const archive = archiver("zip", { zlib: { level: 9 } });
    archive.pipe(res);

    let added = 0;

    for (const row of data) {
      const matchValue = String(row[matchCol]).slice(-4).toLowerCase();
      const newName = String(row[renameCol] || "").trim();
      const folderName = String(row[groupCol] || "Ungrouped").trim();

      const matchedFile = req.files.find(f => {
        const base = path.parse(f.originalname).name;
        return base.slice(-4).toLowerCase() === matchValue;
      });

      if (matchedFile) {
        const ext = path.extname(matchedFile.originalname);
        const zipPath = path.join(folderName, `${newName}${ext}`);
        archive.append(matchedFile.buffer, { name: zipPath });
        added++;
      }
    }

    if (added === 0) archive.append("No matched images found.", { name: "README.txt" });

    await archive.finalize();
  } catch (err) {
    res.status(500).send("Error: " + err.message);
  }
});

app.listen(3000, () => console.log("🚀 Server running on http://localhost:3000"));