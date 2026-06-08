import express from "express";
import { createServer as createViteServer } from "vite";
import Database from "better-sqlite3";
import path from "path";
import { fileURLToPath } from "url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const db = new Database("ktm.db");

// Initialize Database
db.exec(`
  CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT
  );

  CREATE TABLE IF NOT EXISTS prodi (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL
  );

  INSERT OR IGNORE INTO settings (key, value) VALUES ('logo_url', 'https://komputama.ac.id/wp-content/uploads/2022/06/Logo-Komputama-1.png');
  INSERT OR IGNORE INTO settings (key, value) VALUES ('header_text', 'KARTU TANDA MAHASISWA');
  INSERT OR IGNORE INTO settings (key, value) VALUES ('university_name', 'UNIVERSITAS KOMPUTAMA');
  INSERT OR IGNORE INTO settings (key, value) VALUES ('campus_address', 'Jl. Raya Cilacap - Wangon, KM. 12, Cilacap');
  INSERT OR IGNORE INTO settings (key, value) VALUES ('campus_slogan', 'Smart Campus for Future Leaders');
  INSERT OR IGNORE INTO settings (key, value) VALUES ('bg_image_url', 'https://images.unsplash.com/photo-1518770660439-4636190af475?auto=format&fit=crop&q=80&w=1000');
`);

// Check if prodi is empty, add defaults
const prodiCount = db.prepare("SELECT COUNT(*) as count FROM prodi").get() as { count: number };
if (prodiCount.count === 0) {
  const insert = db.prepare("INSERT INTO prodi (name) VALUES (?)");
  ["Teknik Informatika", "Sistem Informasi", "Manajemen Informatika", "Akuntansi"].forEach(p => insert.run(p));
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: '10mb' }));

  // API Routes
  app.get("/api/settings", (req, res) => {
    const rows = db.prepare("SELECT * FROM settings").all() as { key: string, value: string }[];
    const settings = rows.reduce((acc, row) => ({ ...acc, [row.key]: row.value }), {});
    res.json(settings);
  });

  app.post("/api/settings", (req, res) => {
    const { logo_url, header_text, university_name, campus_address, campus_slogan, bg_image_url } = req.body;
    const upsert = db.prepare("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)");
    if (logo_url !== undefined) upsert.run('logo_url', logo_url);
    if (header_text !== undefined) upsert.run('header_text', header_text);
    if (university_name !== undefined) upsert.run('university_name', university_name);
    if (campus_address !== undefined) upsert.run('campus_address', campus_address);
    if (campus_slogan !== undefined) upsert.run('campus_slogan', campus_slogan);
    if (bg_image_url !== undefined) upsert.run('bg_image_url', bg_image_url);
    res.json({ success: true });
  });

  app.get("/api/prodi", (req, res) => {
    const rows = db.prepare("SELECT * FROM prodi").all();
    res.json(rows);
  });

  app.post("/api/prodi", (req, res) => {
    const { name } = req.body;
    db.prepare("INSERT INTO prodi (name) VALUES (?)").run(name);
    res.json({ success: true });
  });

  app.delete("/api/prodi/:id", (req, res) => {
    db.prepare("DELETE FROM prodi WHERE id = ?").run(req.params.id);
    res.json({ success: true });
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(path.join(__dirname, "dist")));
    app.get("*", (req, res) => {
      res.sendFile(path.join(__dirname, "dist", "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
