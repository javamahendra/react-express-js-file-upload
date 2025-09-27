import express from "express";
import multer from "multer";
import { MongoClient } from "mongodb";
import ExcelJS from "exceljs";
import fs from "fs";
import SSE from "express-sse";
import Validator from "fastest-validator";
import cors from "cors";
const app = express();
app.use(cors());
app.use("/errors", express.static("./errors"));
const PORT = 5000;

// ======================
// CONFIG
// ======================
const MONGO_URI = "mongodb://localhost:27017";
const DB_NAME = "mydb";
const COLLECTION_NAME = "employees";
const UPLOAD_DIR = "./uploads";
const ERROR_DIR = "./errors";
const BATCH_SIZE = 5000;
const EXPECTED_HEADERS = ["emp_id", "name", "email", "age", "salary"];

if (!fs.existsSync(UPLOAD_DIR)) fs.mkdirSync(UPLOAD_DIR);
if (!fs.existsSync(ERROR_DIR)) fs.mkdirSync(ERROR_DIR);

// Mongo Client
const client = new MongoClient(MONGO_URI);

// Multer (file upload)
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, UPLOAD_DIR),
  filename: (req, file, cb) => cb(null, Date.now() + "-" + file.originalname),
});
const upload = multer({ storage });

// SSE for progress updates
const sse = new SSE();
app.get("/progress", (req, res) => sse.init(req, res));

// ======================
// VALIDATION
// ======================
const validator = new Validator();

const schema = {
  emp_id: { type: "number", pattern: "^[0-9]+$" },
  name: { type: "string", min: 2 },
  email: { type: "email" },
  age: { type: "number", positive: true, integer: true },
  salary: { type: "number", min: 0 },
};
const check = validator.compile(schema);

// ======================
// PROCESS FILE
// ======================
app.post("/upload", upload.single("file"), async (req, res) => {
  const filePath = req.file.path;
  const fileName = req.file.originalname;
  const errorFile = `${ERROR_DIR}/Errors_${Date.now()}_${fileName}`;

  try {
    await client.connect();
    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);

    const workbook = new ExcelJS.Workbook();
    console.log("Upload file name :", req.file.originalname);
    await workbook.xlsx.readFile(filePath);
    const worksheet = workbook.worksheets[0];

    // Header validation
    const headers = worksheet.getRow(1).values.slice(1); // ignore first empty
    if (JSON.stringify(headers) !== JSON.stringify(EXPECTED_HEADERS)) {
      return res.status(400).json({ message: "Invalid template headers" });
    }

    // Prepare error workbook
    const errorWb = new ExcelJS.Workbook();
    const errorWs = errorWb.addWorksheet("Errors");
    errorWs.addRow([...EXPECTED_HEADERS, "ErrorMessage"]);

    let buffer = [];
    let errorCount = 0;
    let processed = 0;
    const totalRows = worksheet.rowCount - 1; // excluding header

    for (let i = 2; i <= worksheet.rowCount; i++) {
      const row = worksheet.getRow(i).values.slice(1);
      const doc = Object.fromEntries(
        EXPECTED_HEADERS.map((h, idx) => [h, row[idx]])
      );

      const validation = check(doc);
      if (validation === true) {
        buffer.push(doc);
      } else {
        errorCount++;
        errorWs.addRow([...row, validation.map((e) => e.message).join(", ")]);
      }

      if (buffer.length >= BATCH_SIZE) {
        await collection.insertMany(buffer);
        buffer = [];
      }

      processed++;
      console.log(
        "processed :",
        processed,
        " totalRows :",
        totalRows,
        " errorCount :",
        errorCount
      );
      //console.log("totalRows :", totalRows);
      //console.log("errorCount :", errorCount);
      sse.send({ processed, totalRows, errorCount }, "progress");
    }

    // Flush remaining docs
    if (buffer.length > 0) await collection.insertMany(buffer);

    // Save error file
    await errorWb.xlsx.writeFile(errorFile);
    console.log("Upload completed");

    res.json({ message: "Upload complete", errorFile });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Processing failed" });
  } finally {
    fs.unlinkSync(filePath); // cleanup
  }
});

app.listen(PORT, () =>
  console.log(`✅ Server running on http://localhost:${PORT}`)
);
