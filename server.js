import express from "express";
import dotenv from "dotenv";
import ExcelJS from "exceljs";

dotenv.config();
const app = express();
const PORT = Number(process.env.PORT || 3000);
const API_KEY = (process.env.DGIS_API_KEY || "").trim();
const API_URL = "https://catalog.api.2gis.com/3.0/items";

app.use(express.json({ limit: "1mb" }));
app.use(express.static("public"));

function strings(value, out = []) {
  if (Array.isArray(value)) value.forEach(v => strings(v, out));
  else if (value && typeof value === "object") Object.values(value).forEach(v => strings(v, out));
  else if (typeof value === "string" || typeof value === "number") out.push(String(value));
  return out;
}

function contacts(item) {
  const values = strings([item.contact_groups || [], item.contacts || [], item.links || [], item.phone || [], item.phones || []]);
  const phones = new Set(), instagram = new Set(), websites = new Set();
  for (const raw of values) {
    const s = raw.trim();
    const ig = s.match(/https?:\/\/(?:www\.)?instagram\.com\/[A-Za-z0-9._%-]+\/?/ig) || [];
    ig.forEach(url => instagram.add(url));
    const urls = s.match(/(?:https?:\/\/|www\.)[^\s"'<>]+/ig) || [];
    urls.forEach(url => /instagram\.com\//i.test(url) ? instagram.add(url) : websites.add(url.replace(/[),.;]+$/, "")));
    if (!/^https?:\/\//i.test(s)) {
      (s.match(/(?:\+?\d[\d\s().-]{7,}\d)/g) || []).forEach(candidate => {
        const digits = candidate.replace(/\D/g, "");
        if (digits.length >= 10 && digits.length <= 15) phones.add(candidate.trim());
      });
    }
  }
  return { phones: [...phones], instagram: [...instagram], websites: [...websites] };
}

async function search2gis({ query, city, maxPages }) {
  if (!API_KEY) {
    const error = new Error("На сервере не настроен DGIS_API_KEY. Добавьте API-ключ в настройках Render.");
    error.status = 503;
    throw error;
  }
  const found = new Map();
  for (let page = 1; page <= maxPages; page++) {
    const params = new URLSearchParams({
      key: API_KEY, q: query + " " + city, type: "branch", has_site: "false",
      page: String(page), page_size: "50",
      fields: "items.rubrics,items.address,items.links"
    });
    const response = await fetch(API_URL + "?" + params, { signal: AbortSignal.timeout(35000) });
    const payload = await response.json().catch(() => ({}));
    if (!response.ok || (payload.meta?.code && payload.meta.code !== 200)) {
      const detail = payload.meta?.error ?? payload.error ?? payload.message ?? payload.meta?.code ?? response.statusText ?? "Неизвестная ошибка";
      const readable = typeof detail === "string" ? detail : JSON.stringify(detail);
      const error = new Error("2ГИС (" + (payload.meta?.code || response.status) + "): " + readable);
      error.status = 502;
      throw error;
    }
    const items = payload.result?.items || [];
    for (const item of items) {
      const c = contacts(item);
      if (c.websites.length) continue;
      const row = {
        id: String(item.id || ""),
        name: String(item.name || item.name_ex?.primary || "Без названия"),
        address: String(item.address_name || item.full_address_name || ""),
        phone: c.phones.join(", "),
        instagram: c.instagram.join(", "),
        site: ""
      };
      found.set(row.id || row.name + "|" + row.address, row);
    }
    if (items.length < 50) break;
  }
  return [...found.values()];
}

app.post("/api/search", async (req, res) => {
  try {
    const query = String(req.body?.query || "").trim();
    const city = String(req.body?.city || "").trim();
    const maxPages = Math.max(1, Math.min(10, Number(req.body?.maxPages || 3)));
    if (!query || !city) return res.status(400).json({ error: "Укажите город и категорию." });
    if (query.length > 100 || city.length > 100) return res.status(400).json({ error: "Слишком длинный запрос." });
    const rows = await search2gis({ query, city, maxPages });
    res.json({ rows, count: rows.length });
  } catch (error) {
    console.error(error);
    res.status(error.status || 500).json({ error: error.message || "Ошибка сервера." });
  }
});

app.post("/api/export", async (req, res) => {
  try {
    const rows = Array.isArray(req.body?.rows) ? req.body.rows.slice(0, 5000) : [];
    if (!rows.length) return res.status(400).json({ error: "Нет данных для экспорта." });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Компании без сайта");
    sheet.columns = [
      { header: "Компания", key: "name", width: 34 },
      { header: "Адрес", key: "address", width: 42 },
      { header: "Телефон", key: "phone", width: 25 },
      { header: "Instagram", key: "instagram", width: 34 },
      { header: "ID 2ГИС", key: "id", width: 22 }
    ];
    sheet.addRows(rows.map(r => Object.fromEntries(["name","address","phone","instagram","id"].map(k => [k, String(r[k] || "")]))));
    sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    sheet.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF263B59" } };
    sheet.views = [{ state: "frozen", ySplit: 1 }];
    sheet.autoFilter = { from: "A1", to: "E1" };
    const buffer = await workbook.xlsx.writeBuffer();
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition", 'attachment; filename="2gis_companies.xlsx"');
    res.send(Buffer.from(buffer));
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Не удалось создать Excel-файл." });
  }
});

app.get("/api/health", (_req, res) => res.json({ ok: true, apiKeyConfigured: Boolean(API_KEY) }));
app.listen(PORT, () => console.log("2GIS Business Finder listening on port " + PORT));
