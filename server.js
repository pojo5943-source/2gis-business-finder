import express from "express";
import ExcelJS from "exceljs";

const app = express();
const PORT = Number(process.env.PORT || 3000);
const PHOTON_URL = "https://photon.komoot.io/api/";
const OVERPASS_URL = "https://overpass-api.de/api/interpreter";
const USER_AGENT = "OpenStreetMapBusinessFinder/1.0 (public data search)";
app.use(express.json({ limit: "1mb" }));
app.use(express.static("public", { etag: false, lastModified: false, maxAge: 0, setHeaders(res) { res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, proxy-revalidate"); } }));

const geocodeCache = new Map();
let lastGeocodeAt = 0;
let overpassBusy = false;

const CATEGORIES = [
  { keys: ["салон красоты","салоны красоты","beauty salon","косметология","косметолог"], selectors: ['["shop"="beauty"]','["shop"="hairdresser"]','["craft"="beautician"]'] },
  { keys: ["парикмахерская","парикмахерские","барбершоп","barber","hairdresser"], selectors: ['["shop"="hairdresser"]','["shop"="beauty"]'] },
  { keys: ["стоматология","стоматологии","стоматолог","dentist"], selectors: ['["amenity"="dentist"]'] },
  { keys: ["кафе","кофейня","кофейни","cafe"], selectors: ['["amenity"="cafe"]'] },
  { keys: ["ресторан","рестораны","restaurant"], selectors: ['["amenity"="restaurant"]'] },
  { keys: ["магазин","магазины","продукты","супермаркет","supermarket"], selectors: ['["shop"="supermarket"]','["shop"="convenience"]'] },
  { keys: ["цветочный","цветы","цветочные магазины","florist"], selectors: ['["shop"="florist"]'] },
  { keys: ["автосервис","автосервисы","ремонт автомобилей","car repair"], selectors: ['["shop"="car_repair"]'] },
  { keys: ["фитнес","спортзал","спортзалы","fitness","gym"], selectors: ['["leisure"="fitness_centre"]','["leisure"="sports_centre"]'] },
  { keys: ["гостиница","отель","отели","hotel"], selectors: ['["tourism"="hotel"]','["tourism"="guest_house"]'] },
  { keys: ["аптека","аптеки","pharmacy"], selectors: ['["amenity"="pharmacy"]'] },
  { keys: ["ветклиника","ветеринар","ветеринарная клиника","veterinary"], selectors: ['["amenity"="veterinary"]'] },
  { keys: ["пекарня","пекарни","bakery"], selectors: ['["shop"="bakery"]'] },
  { keys: ["юрист","юристы","адвокат","адвокаты","lawyer"], selectors: ['["office"="lawyer"]'] },
  { keys: ["недвижимость","агентство недвижимости","риелтор","real estate"], selectors: ['["office"="estate_agent"]'] }
];

function getCategory(query) {
  const q = query.toLowerCase().trim();
  return CATEGORIES.find(c => c.keys.some(k => q.includes(k) || k.includes(q)));
}
function clean(v) { return String(v || "").trim(); }
function addressFrom(tags) {
  const parts = [tags["addr:street"], tags["addr:housenumber"], tags["addr:suburb"], tags["addr:city"]].filter(Boolean);
  return parts.join(", ") || tags["addr:full"] || tags["address"] || "";
}
function first(tags, keys) {
  for (const key of keys) if (tags[key]) return clean(tags[key]);
  return "";
}
async function geocode(city) {
  const cacheKey = city.toLowerCase();
  if (geocodeCache.has(cacheKey)) return geocodeCache.get(cacheKey);

  // Primary geocoder: Photon. If the public instance is unreachable from
  // the hosting provider, fall back to Nominatim instead of failing the search.
  try {
    const url = new URL(PHOTON_URL);
    url.search = new URLSearchParams({ q: city, limit: "1", lang: "en" });
    const response = await fetch(url, {
      headers: { "User-Agent": USER_AGENT, "Accept": "application/json" },
      signal: AbortSignal.timeout(10000)
    });
    if (response.ok) {
      const results = await response.json();
      const feature = results.features?.[0];
      const coordinates = feature?.geometry?.coordinates;
      if (coordinates?.length === 2) {
        const [lon, lat] = coordinates;
        const point = { lat: Number(lat), lon: Number(lon), displayName: feature.properties?.name || city };
        geocodeCache.set(cacheKey, point);
        return point;
      }
    }
    console.warn("Photon geocoder unavailable or returned no result; trying Nominatim.");
  } catch (error) {
    console.warn("Photon geocoder request failed; trying Nominatim:", error.message);
  }

  // Nominatim fallback. Requests are cached and throttled to respect its
  // public-service usage policy (one request per second).
  const waitMs = Math.max(0, 1100 - (Date.now() - lastGeocodeAt));
  if (waitMs) await new Promise(resolve => setTimeout(resolve, waitMs));
  lastGeocodeAt = Date.now();

  const fallbackUrl = new URL("https://nominatim.openstreetmap.org/search");
  fallbackUrl.search = new URLSearchParams({ q: city, format: "jsonv2", limit: "1" });
  let fallbackResponse;
  try {
    fallbackResponse = await fetch(fallbackUrl, {
      headers: { "User-Agent": USER_AGENT, "Accept": "application/json" },
      signal: AbortSignal.timeout(15000)
    });
  } catch (error) {
    throw new Error("Не удалось подключиться к сервисам определения города (Photon и Nominatim). Проверь доступ Render к внешним сервисам. Подробности: " + error.message);
  }
  if (!fallbackResponse.ok) {
    throw new Error("Сервис определения города временно недоступен (HTTP " + fallbackResponse.status + "). Попробуй позже.");
  }
  const fallbackResults = await fallbackResponse.json();
  const place = fallbackResults?.[0];
  if (!place?.lat || !place?.lon) {
    throw new Error("Не удалось найти город. Укажи город и страну, например: Berlin, Germany.");
  }
  const point = { lat: Number(place.lat), lon: Number(place.lon), displayName: place.display_name || city };
  geocodeCache.set(cacheKey, point);
  return point;
}
function buildOverpassQuery(point, selectors) {
  const clauses = selectors.map(selector => "nwr(around:10000," + point.lat + "," + point.lon + ")" + selector + ";").join("\n");
  return '[out:json][timeout:45];\n(\n' + clauses + '\n);\nout center tags;';
}
async function searchOpenStreetMap({ query, city, maxPages }) {
  const category = getCategory(query);
  if (!category) {
    const error = new Error("Пока не поддерживается эта категория. Попробуй: салоны красоты, стоматологии, кафе, рестораны, магазины, цветочные, автосервисы, фитнес, гостиницы, аптеки, ветеринарные клиники, пекарни, юристы или недвижимость.");
    error.status = 400;
    throw error;
  }
  if (overpassBusy) {
    const error = new Error("Сейчас выполняется другой поиск. Подожди немного и попробуй снова.");
    error.status = 429;
    throw error;
  }
  overpassBusy = true;
  try {
    const point = await geocode(city);
    const body = buildOverpassQuery(point, category.selectors);
    const response = await fetch(OVERPASS_URL, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8", "User-Agent": USER_AGENT },
      body: new URLSearchParams({ data: body }),
      signal: AbortSignal.timeout(55000)
    });
    if (!response.ok) throw new Error("OpenStreetMap Overpass временно недоступен (" + response.status + "). Попробуй позже.");
    const payload = await response.json();
    const maxResults = Math.min(500, maxPages * 50);
    const rows = new Map();
    for (const item of payload.elements || []) {
      const tags = item.tags || {};
      const website = first(tags, ["website", "contact:website", "url"]);
      if (website) continue;
      const name = first(tags, ["name", "brand", "operator"]);
      if (!name) continue;
      const phone = first(tags, ["contact:phone", "phone", "contact:mobile", "mobile"]);
      const instagram = first(tags, ["contact:instagram", "instagram"]);
      const id = "osm-" + item.type + "-" + item.id;
      const row = {
        id,
        name,
        address: addressFrom(tags),
        phone,
        instagram: instagram ? (instagram.startsWith("http") ? instagram : "https://instagram.com/" + instagram.replace(/^@/, "")) : "",
        osmUrl: "https://www.openstreetmap.org/" + item.type + "/" + item.id
      };
      rows.set(id, row);
      if (rows.size >= maxResults) break;
    }
    return [...rows.values()];
  } finally {
    overpassBusy = false;
  }
}

app.post("/api/search", async (req, res) => {
  try {
    const query = clean(req.body?.query);
    const city = clean(req.body?.city);
    const maxPages = Math.max(1, Math.min(10, Number(req.body?.maxPages || 3)));
    if (!query || !city) return res.status(400).json({ error: "Укажи город и категорию." });
    if (query.length > 100 || city.length > 100) return res.status(400).json({ error: "Слишком длинный запрос." });
    const rows = await searchOpenStreetMap({ query, city, maxPages });
    res.json({ rows, count: rows.length, source: "OpenStreetMap" });
  } catch (error) {
    console.error(error);
    res.status(error.status || 502).json({ error: error.message || "Ошибка поиска." });
  }
});
app.post("/api/export", async (req, res) => {
  try {
    const rows = Array.isArray(req.body?.rows) ? req.body.rows.slice(0, 5000) : [];
    if (!rows.length) return res.status(400).json({ error: "Нет данных для экспорта." });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Потенциальные клиенты");
    const keys = ["name","phone","social","website","category","city","source","addedAt"];
    sheet.columns = [
      { header: "Компания", key: "name", width: 34 },
      { header: "Телефон", key: "phone", width: 24 },
      { header: "Соцсеть / профиль", key: "social", width: 42 },
      { header: "Сайт", key: "website", width: 36 },
      { header: "Категория", key: "category", width: 24 },
      { header: "Город", key: "city", width: 20 },
      { header: "Источник контакта", key: "source", width: 44 },
      { header: "Дата добавления", key: "addedAt", width: 26 }
    ];
    sheet.addRows(rows.map(r => Object.fromEntries(keys.map(k => [k, String(r[k] || "")]))));
    sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    sheet.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF263B59" } };
    sheet.views = [{ state: "frozen", ySplit: 1 }];
    sheet.autoFilter = { from: "A1", to: "H1" };
    const buffer = await workbook.xlsx.writeBuffer();
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition", 'attachment; filename="business_leads.xlsx"');
    res.send(Buffer.from(buffer));
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Не удалось создать Excel-файл." });
  }
});
app.get("/api/health", (_req, res) => res.json({ ok: true, source: "Public web search and manually saved business leads", apiKeyRequired: false }));
app.listen(PORT, () => console.log("Business Leads Finder listening on port " + PORT));
