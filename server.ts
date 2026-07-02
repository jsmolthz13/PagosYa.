import express from "express";
import path from "path";
import dotenv from "dotenv";
import { fileURLToPath } from "url";
import https from "https";
import fs from "fs";

dotenv.config();

const app = express();
const PORT = 3000;

app.use(express.json({ limit: "20mb" }));

// Rewrite proxy URLs (e.g., /p/6253a467-9881-4b3a-b5de-cce086aa1f45/assets/index.js -> /assets/index.js)
app.use((req, res, next) => {
  const match = req.url.match(/^\/p\/[a-zA-Z0-9-]{1,}(.*)/);
  if (match) {
    const oldUrl = req.url;
    req.url = match[1] || "/";
    console.log(`[Proxy Rewrite] ${oldUrl} -> ${req.url}`);
  }
  next();
});

// Cache for BCV Rates
let cachedRates: { usd: number; eur: number; updatedAt: string } | null = null;
let cacheTime = 0;
const CACHE_DURATION = 10 * 60 * 1000; // 10 minutes cache

// Helper function to scrape BCV directly with rejection of unauthorized certificates if needed
function scrapeBcvRates(): Promise<{ usd: number | null; eur: number | null }> {
  return new Promise((resolve) => {
    const options = {
      hostname: "www.bcv.org.ve",
      port: 443,
      path: "/",
      method: "GET",
      rejectUnauthorized: false, // Prevents certificate validation failures on Venezuelan state domains
      headers: {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
        "Accept-Language": "es-ES,es;q=0.8,en-US;q=0.5,en;q=0.3"
      }
    };

    const req = https.get(options, (res) => {
      let data = "";
      res.on("data", (chunk) => {
        data += chunk;
      });
      res.on("end", () => {
        try {
          // Robust regex matching ID "dolar" and ID "euro" container strong contents
          const dolarMatch = data.match(/id=["']dolar["'][\s\S]*?<strong[\s\S]*?>([\d,.\s]+)<\/strong>/i);
          const euroMatch = data.match(/id=["']euro["'][\s\S]*?<strong[\s\S]*?>([\d,.\s]+)<\/strong>/i);
          
          let usd: number | null = null;
          let eur: number | null = null;

          if (dolarMatch && dolarMatch[1]) {
            const valStr = dolarMatch[1].trim().replace(/\s+/g, "").replace(",", ".");
            const parsed = parseFloat(valStr);
            if (!isNaN(parsed) && parsed > 0) usd = parsed;
          }

          if (euroMatch && euroMatch[1]) {
            const valStr = euroMatch[1].trim().replace(/\s+/g, "").replace(",", ".");
            const parsed = parseFloat(valStr);
            if (!isNaN(parsed) && parsed > 0) eur = parsed;
          }

          resolve({ usd, eur });
        } catch (e) {
          console.error("[Scraper Error] Parsing exception:", e);
          resolve({ usd: null, eur: null });
        }
      });
    });

    req.on("error", (e) => {
      console.error("[Scraper Error] HTTP Request error:", e);
      resolve({ usd: null, eur: null });
    });

    req.setTimeout(6000, () => {
      req.destroy();
      resolve({ usd: null, eur: null });
    });
  });
}

// Route to fetch real-time BCV exchange rates
app.get("/api/bcv-rates", async (req, res) => {
  const now = Date.now();
  if (cachedRates && (now - cacheTime < CACHE_DURATION)) {
    return res.json(cachedRates);
  }

  // Sensible, close to real-life fallback rates in case everything fails
  let finalUsd = 40.50;
  let finalEur = 44.10;
  let success = false;

  // 1. Try DolarAPI.com first (highly stable proxy)
  try {
    const usdRes = await fetch("https://ve.dolarapi.com/v1/dolares/oficial");
    if (usdRes.ok) {
      const usdData: any = await usdRes.json();
      if (usdData && typeof usdData.promedio === "number" && usdData.promedio > 0) {
        finalUsd = usdData.promedio;
        success = true;
      } else if (usdData && typeof usdData.venta === "number" && usdData.venta > 0) {
        finalUsd = usdData.venta;
        success = true;
      }
    }

    const eurRes = await fetch("https://ve.dolarapi.com/v1/euro");
    if (eurRes.ok) {
      const eurData: any = await eurRes.json();
      if (eurData && typeof eurData.promedio === "number" && eurData.promedio > 0) {
        finalEur = eurData.promedio;
      } else if (eurData && typeof eurData.venta === "number" && eurData.venta > 0) {
        finalEur = eurData.venta;
      }
    } else {
      // rough dynamic fallback for euro if only usd was retrieved
      if (success) finalEur = finalUsd * 1.085;
    }
  } catch (err) {
    console.error("[Rates API] DolarAPI fetch failed:", err);
  }

  // 2. Backup Direct Scraper if DolarAPI failed or returned invalid data
  if (!success) {
    console.log("[Rates API] Trying direct backup scrape of bcv.org.ve...");
    const scraped = await scrapeBcvRates();
    if (scraped.usd) {
      finalUsd = scraped.usd;
      success = true;
    }
    if (scraped.eur) {
      finalEur = scraped.eur;
    } else if (scraped.usd) {
      finalEur = scraped.usd * 1.085;
    }
  }

  // If previous fetch succeeded once but this one failed, keep using the old cache
  if (!success && cachedRates) {
    console.log("[Rates API] Both methods failed, serving old cached rates...");
    return res.json(cachedRates);
  }

  cachedRates = {
    usd: parseFloat(finalUsd.toFixed(4)),
    eur: parseFloat(finalEur.toFixed(4)),
    updatedAt: new Date().toISOString()
  };
  cacheTime = now;

  console.log(`[Rates API] Updated BCV Rates: USD = ${cachedRates.usd}, EUR = ${cachedRates.eur}`);
  res.json(cachedRates);
});

// Basic Health Check
app.get("/api/health", (req, res) => {
  res.json({ status: "ok", time: new Date().toISOString() });
});

// Expose Firebase config securely
app.get("/api/firebase-config", (req, res) => {
  try {
    const configPath = path.join(process.cwd(), "firebase-applet-config.json");
    if (fs.existsSync(configPath)) {
      const configRaw = fs.readFileSync(configPath, "utf-8");
      res.json(JSON.parse(configRaw));
    } else {
      res.status(404).json({ error: "Firebase applet config not found" });
    }
  } catch (err: any) {
    res.status(500).json({ error: err.message });
  }
});

async function startServer() {
  // Robustly find directory name in ESM/CJS environments
  const currentDir = typeof __dirname !== "undefined"
    ? __dirname
    : path.dirname(fileURLToPath(import.meta.url));

  // If we are running the compiled dist/server.cjs, we are in production
  const isProduction = process.env.NODE_ENV === "production" || currentDir.includes("dist");

  if (!isProduction) {
    console.log("[Development] Initializing Vite development server...");
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    // In production, the bundled file is in /dist, so the static assets are in the same folder.
    const distPath = currentDir;
    console.log(`[Production] Serving static files from: ${distPath}`);

    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      const indexPath = path.join(distPath, "index.html");
      res.sendFile(indexPath, (err) => {
        if (err) {
          console.error(`Error sending index.html from ${indexPath}:`, err);
          res.status(500).send("Error loading application resources. Please try again.");
        }
      });
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`PagoYa Server running on http://localhost:${PORT}`);
  });
}

startServer();
