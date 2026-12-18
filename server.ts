import express from 'express';
import { createServer as createViteServer } from 'vite';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

async function startServer() {
  const app = express();
  const PORT = Number(process.env.PORT) || 3000;
  const isProd = process.env.NODE_ENV === 'production';

  // API endpoint to fetch spreadsheet tabs / sheets dynamically
  app.get('/api/sheets', async (req, res) => {
    try {
      const GOOGLE_SHEET_ID = '1BucWhfksqE1Rs_c_t2NWMY15Sx9h__7qv79I51b1U2k';
      const response = await fetch(`https://docs.google.com/spreadsheets/d/${GOOGLE_SHEET_ID}/htmlview`);
      if (!response.ok) {
        throw new Error(`Failed to fetch spreadsheet: ${response.statusText}`);
      }
      const html = await response.text();
      
      const matches = [...html.matchAll(/name:\s*"([^"]+)"[\s\S]*?gid:\s*"(\d+)"/g)];
      const sheets = matches.map(m => {
        let sheetName = m[1];
        try {
          sheetName = JSON.parse(`"${sheetName}"`);
        } catch {
          sheetName = sheetName.replace(/\\/g, '');
        }
        return {
          name: sheetName,
          gid: m[2]
        };
      }).filter(s => s.name.includes('ครั้งที่')); // Only price edition sheets (ครั้งที่ ...)

      res.json({ sheets });
    } catch (error: any) {
      console.error('Error fetching sheets:', error);
      res.status(500).json({ error: error.message || 'Failed to fetch sheets' });
    }
  });

  if (!isProd) {
    // Create Vite server in middleware mode for development
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    // Serve static files in production
    app.use(express.static(path.join(__dirname, 'dist')));
    app.get('*', (req, res) => {
      res.sendFile(path.join(__dirname, 'dist', 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
