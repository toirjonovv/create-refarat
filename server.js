import "dotenv/config";
import express from "express";
import cors from "cors";
import path from "path";
import { fileURLToPath } from "url";
import { buildGeneratedDocument } from "./services/generator.js";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json());
app.use(express.static(__dirname));

app.post("/api/generate", async (req, res) => {
  try {
    const { buffer, filename, mimeType } = await buildGeneratedDocument(req.body);
    const encodedName = encodeURIComponent(filename);

    res.setHeader("Content-Type", mimeType);
    res.setHeader("Content-Disposition", `attachment; filename="${encodedName}"; filename*=UTF-8''${encodedName}`);
    res.send(buffer);
  } catch (err) {
    console.error("Server generatsiya xatosi:", err);
    res.status(500).json({
      error: err.message || "Hujjat tayyorlashda kutilmagan xatolik yuz berdi.",
    });
  }
});

app.listen(PORT, () => {
  console.log(`✨ Ilhom Studiya ishga tushdi: http://localhost:${PORT}`);
});