import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: '10mb' }));

  // API Proxy endpoint for Google Apps Script to prevent client-side CORS issues
  app.post('/api/apps-script-proxy', async (req, res) => {
    try {
      const { sheetsUrl, payload } = req.body;
      if (!sheetsUrl) {
        return res.status(400).json({ error: 'sheetsUrl is required' });
      }

      // Forward request to Google Apps Script Web App URL
      const response = await fetch(sheetsUrl, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify(payload),
        redirect: 'follow',
      });

      const data = await response.json();
      return res.json(data);
    } catch (error: any) {
      console.error('Google Apps Script proxy error:', error);
      return res.status(500).json({
        status: 'error',
        message: error.message || 'Failed to connect to Google Apps Script endpoint',
      });
    }
  });

  app.get('/api/health', (req, res) => {
    res.json({ status: 'ok', time: new Date().toISOString() });
  });

  // Vite middleware for development vs static serve for production
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`⚽ Escolinha de Futebol server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
