require('dotenv').config();
const express = require('express');
const { MongoClient } = require('mongodb');
const ExcelJS = require('exceljs');
const cors = require('cors');

const app = express();
app.use(cors());
app.use(express.json());

/* 🔥 DB URI MAPPING */
const DB_MAPPING = {
  consonite: process.env.MONGO_URI_CONSONITE, // ⭐ added
  wallstreet: process.env.MONGO_URI_WALLSTREET,
  ipl: process.env.MONGO_URI_IPL,
  startup: process.env.MONGO_URI_STARTUP,
  jugaad: process.env.MONGO_URI_JUGAAD
};

/* 🔥 COLLECTION MAPPING */
const COLLECTION_MAPPING = {
  consonite: 'tickets',   // ⭐ consonite collection name
  wallstreet: 'users',
  startup: 'startups',
  ipl: 'teams',
  jugaad: 'teams'
};

app.get('/api/export', async (req, res) => {
  const { event } = req.query;

  const uri = DB_MAPPING[event];
  const collectionName = COLLECTION_MAPPING[event];

  if (!uri || !collectionName) {
    return res.status(400).send("Invalid event configuration.");
  }

  const client = new MongoClient(uri);

  try {
    await client.connect();

    const db = client.db('test'); // change if db name different
    const data = await db.collection(collectionName).find({}).toArray();

    if (!data.length) {
      return res.status(404).send(`No data found in ${collectionName}`);
    }

    // 🔥 dynamic headers
    const keys = new Set();
    data.forEach(item => {
      Object.keys(item).forEach(key => {
        if (key !== "__v" && key !== "_id") keys.add(key);
      });
    });

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet(`${event} Data`);

    sheet.columns = Array.from(keys).map(key => ({
      header: key.toUpperCase(),
      key: key,
      width: 25
    }));

    sheet.addRows(data);

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );

    res.setHeader(
      'Content-Disposition',
      `attachment; filename=${event}_export.xlsx`
    );

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error("❌ Export Error:", err);
    res.status(500).send("Database connection failed.");
  } finally {
    await client.close();
  }
});

const PORT = process.env.PORT || 5000;
app.listen(PORT, () => {
  console.log(`✅ Export server running on ${PORT}`);
});
