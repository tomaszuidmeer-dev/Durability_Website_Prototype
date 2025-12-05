
const express = require("express");
const cors = require("cors");

const app = express();
app.use(cors());
app.use(express.json({ limit: "20mb" }));

// Serve the static frontend (index.html, workplans.html, styles.css)
const path = require("path");
app.use(express.static(path.join(__dirname)));

// Upload endpoint with logging
app.post("/api/upload", (req, res) => {
  const { rows } = req.body || {};
  if (!Array.isArray(rows)) {
    return res.status(400).json({ message: "Bad payload" });
  }

  console.log(`Received batch with ${rows.length} rows`);
  rows.slice(0, 3).forEach((r, i) => {
    const code = r.Code ?? "(no Code)";
    const group = r.Group ?? "(no Group)";
    console.log(`Row ${i + 1}: Code=${code} Group=${group}`);
  });

  const processed = rows.map((r, idx) => ({
    index: idx,
    status: "ok",
    id: Math.random().toString(36).slice(2, 8)
  }));

  res.json({ message: `Received ${rows.length} rows.`, results: processed });
});

const PORT = 3000;
app.listen(PORT, () => console.log(`Server running at http://localhost:${PORT}`));
