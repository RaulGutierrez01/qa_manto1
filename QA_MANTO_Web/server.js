require("dotenv").config();

const path = require("path");
const express = require("express");
const helmet = require("helmet");
const multer = require("multer");
const { compareAndUpdate } = require("./proveedor-service");
const { rateLimit } = require("express-rate-limit");

const app = express();
const PORT = Number(process.env.PORT || 3000);
const ROOT = __dirname;

app.disable("x-powered-by");
app.set("trust proxy", 1);
app.use(helmet({
  contentSecurityPolicy: {
    directives: {
      defaultSrc: ["'self'"],
      scriptSrc: ["'self'", "https://cdn.jsdelivr.net", "https://fonts.googleapis.com"],
      styleSrc: ["'self'", "'unsafe-inline'", "https://fonts.googleapis.com"],
      fontSrc: ["'self'", "https://fonts.gstatic.com", "data:"],
      imgSrc: ["'self'", "data:", "https:"],
      connectSrc: ["'self'"]
    }
  }
}));
app.use(express.json({ limit: "1mb" }));
app.use("/api/", rateLimit({ windowMs: 60 * 1000, limit: 90, standardHeaders: "draft-8", legacyHeaders: false }));

const EXCEL_ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 25 * 1024 * 1024, files: 2 },
  fileFilter: (req, file, cb) => {
    if (!/\.xlsx$/i.test(file.originalname || "")) {
      const err = new Error("Solo se aceptan archivos Excel (.xlsx).");
      err.status = 400;
      return cb(err);
    }
    cb(null, true);
  }
});

function isXlsxBuffer(buf) {
  return Buffer.isBuffer(buf) && buf.length > 4 && EXCEL_ZIP_MAGIC.every((b, i) => buf[i] === b);
}

app.post(
  "/api/proveedor/comparar",
  upload.fields([{ name: "template", maxCount: 1 }, { name: "acaloven", maxCount: 1 }]),
  async (req, res, next) => {
    try {
      const template = req.files?.template?.[0];
      const acaloven = req.files?.acaloven?.[0];
      if (!template) return res.status(400).json({ error: "Adjunte el archivo de plantilla (CASE REGISTER 1A + COPA USAGE)." });
      if (!acaloven) return res.status(400).json({ error: "Adjunte el archivo descargable (ACALOVEN)." });
      if (!isXlsxBuffer(template.buffer)) return res.status(400).json({ error: "El archivo de plantilla no es un Excel (.xlsx) válido." });
      if (!isXlsxBuffer(acaloven.buffer)) return res.status(400).json({ error: "El archivo ACALOVEN no es un Excel (.xlsx) válido." });

      const { buffer, report } = await compareAndUpdate(template.buffer, acaloven.buffer);
      res.json({
        ...report,
        fileName: "CASE_REGISTER_1A_ACTUALIZADO.xlsx",
        fileBase64: buffer.toString("base64")
      });
    } catch (error) {
      if (!error.status) error.status = 422;
      next(error);
    }
  }
);

app.use("/src", express.static(path.join(ROOT, "src")));
app.use("/data", express.static(path.join(ROOT, "data")));

app.get(/.*/, (req, res, next) => {
  if (req.path.startsWith("/api/")) return next();
  res.sendFile(path.join(ROOT, "index.html"));
});

app.use((error, req, res, next) => {
  console.error("[QA MANTO]", error);
  const status = Number(error.status || (error.name === "MulterError" ? 400 : 500));
  res.status(status).json({
    error: error.message || "Ocurrió un error interno."
  });
});

app.listen(PORT, "0.0.0.0", () => {
  console.log(`QA MANTO escuchando en el puerto ${PORT}`);
});
