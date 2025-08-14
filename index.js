const express = require("express");
const mongoose = require("mongoose");
const cors = require("cors");
const bodyParser = require("body-parser");
const app = express();
const ExcelJS = require("exceljs");
require('dotenv').config();
const crypto = require('crypto'); // Add at top
const jwt = require("jsonwebtoken");
const SECRET_KEY = process.env.JWT_SECRET || "mysecret"; // env me rakhna best hai

mongoose.connect(process.env.MONGO_URI, {
  useNewUrlParser: true,
  useUnifiedTopology: true,
});

const userSchema = new mongoose.Schema({
  username: String,
  password: String,
}, { collection: 'User' });

const User = mongoose.model("User", userSchema);

const entrySchema = new mongoose.Schema({
  brand: String,
  date: String,
  status: String,
  totalSales: Number,
}, { collection: 'Missing_Data' });

const Entry = mongoose.model("Entry", entrySchema);

const brandSchema = new mongoose.Schema({
  name: { type: String, unique: true }
}, { collection: 'Brand' });

const Brand = mongoose.model("Brand", brandSchema);

app.use(cors());
app.use(bodyParser.json());

app.post("/api/login", async (req, res) => {
  const { username, password } = req.body;
  const user = await User.findOne({ username, password });
  if (user) {
    const token = jwt.sign({ username }, SECRET_KEY, { expiresIn: "1h" }); // 1 hour valid
    res.json({ success: true, token });
  } else {
    res.json({ success: false, message: "Invalid username or password" });
  }
});

function authMiddleware(req, res, next) {
  const token = req.headers['authorization'];
  if (!token) {
    return res.status(401).send("Unauthorized: No token provided");
  }
  try {
    const decoded = jwt.verify(token, SECRET_KEY); // verify expiry
    req.user = decoded; // user info available in req.user
    next();
  } catch (err) {
    return res.status(401).send("Unauthorized: Invalid or expired token");
  }
}

app.post("/api/entry", async (req, res) => {
  try {
    const { brand, date, status, totalSales } = req.body;
    const entry = new Entry({ brand, date, status, totalSales: status === "Data Found" ? Number(totalSales) : undefined });
    await entry.save();
    res.status(201).send("Saved");
  } catch (err) {
    res.status(500).send("Error saving data");
  }
});

app.get("/api/entries", authMiddleware, async (req, res) => {
  const { brand } = req.query;
  const entries = await Entry.find(brand ? { brand } : {});
  res.json(entries);
});

app.delete("/api/entries/brand-date", authMiddleware, async (req, res) => {
  const { brand, mode, date } = req.body;
  if (mode === "all") {
    if (!brand) {
      // No brand selected, delete all entries
      await Entry.deleteMany({});
      return res.send("All sales data deleted");
    } else {
      // Brand selected, delete all entries for that brand
      await Entry.deleteMany({ brand });
      return res.send("All data for brand deleted");
    }
  } else if (mode === "custom" && brand && date) {
    // Custom date delete for selected brand only
    await Entry.deleteMany({ brand, date });
    return res.send("Custom date data deleted");
  } else {
    return res.status(400).send("Invalid request");
  }
});

// Get all brands
app.get("/api/brands", authMiddleware, async (req, res) => {
  const brands = await Brand.find({});
  res.json(brands.map(b => b.name));
});

// Add a new brand
app.post("/api/brands", async (req, res) => {
  const { name } = req.body;
  if (!name) return res.status(400).send("Brand name required");
  try {
    await Brand.create({ name });
    res.status(201).send("Brand added");
  } catch (err) {
    res.status(400).send("Brand already exists");
  }
});

// Remove a brand
app.delete("/api/brands", authMiddleware, async (req, res) => {
  const { name } = req.body;
  await Brand.deleteOne({ name });
  res.send("Brand removed");
});

async function seedBrands() {
  const initialBrands = [
    "KFC", "Levi's", "American Tourister", "Clovia", "Mumbai Meri Jaan",
    "Looks Salon", "Liberty", "Bata", "Pantaloons", "Shoppers Stop",
    "Forest Essentials", "Mia by Tanishq", "Madame", "Killer Jeans",
    "Market 99", "Kailash Parbat", "Burger Singh", "LED", "Baggit", "Adidas",
    "Baskin Robbins", "Wooden Street", "Sports Station", "BURGER BRO",
    "MARS", "Pizza Hut", "Arrow", "Himalaya Opticals", "Subway", "Keventers",
    "Kiaasa", "Mamaearth", "Crocs", "Numero Uno", "Chatkaaz", "McDonald's",
    "Rare Rabbit", "Zivame", "Crossword", "Jus Jumpin", "Mr. D.I.Y",
    "Spykar", "Mr. Sandwich", "U.S.POLO ASSN.", "Bodycare", "Forever 52",
    "Parcos", "Silver Pearl",
  ];
  for (let name of initialBrands) {
    try { await Brand.create({ name }); } catch { }
  }
}

app.get("/api/export", authMiddleware, async (req, res) => {
  const { brand } = req.query;
  const filter = brand ? { brand } : {};
  const data = await Entry.find(filter);

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Missing Sales");
  sheet.columns = [
    { header: "Brand", key: "brand", width: 25 },
    { header: "Date", key: "date", width: 15 },
    { header: "Status", key: "status", width: 20 },
    { header: "Total Sales", key: "totalSales", width: 15 },
  ];

  data.forEach((row) => sheet.addRow(row));

  sheet.columns.forEach((col) => {
    col.eachCell((cell) => {
      cell.alignment = { vertical: "middle", horizontal: "center" };
    });
  });

  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition", `attachment; filename=${brand ? brand : "all"}_sales.xlsx`);

  await workbook.xlsx.write(res);
  res.end();
});

const path = require('path');
app.use(express.static(path.join(__dirname, 'dist')));
app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'dist', 'index.html'));
});

const PORT = process.env.PORT || 5000;
app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});


//////////////////////////////////////////////////////////////////////////////////////////////////////////

// seedBrands();