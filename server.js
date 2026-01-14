import express from 'express';
import cors from 'cors';
import dotenv from 'dotenv';
import path from 'path';
import { fileURLToPath } from 'url';

// 加载环境变量
dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3001;

app.use(cors());
app.use(express.json());

// AI 代理接口
app.post('/api/chat', async (req, res) => {
  const { model, messages, temperature } = req.body;
  
  const AI_API_KEY = process.env.AI_API_KEY;
  const AI_BASE_URL = process.env.AI_BASE_URL;
  const DEFAULT_MODEL = process.env.AI_MODEL;

  if (!AI_API_KEY || !AI_BASE_URL) {
    return res.status(500).json({ error: { message: 'Server configuration error: Missing API Key or Base URL' } });
  }

  try {
    console.log(`[Proxy] Sending request to ${AI_BASE_URL}/chat/completions`);
    console.log(`[Proxy] Model: ${model || DEFAULT_MODEL}`);
    
    const response = await fetch(`${AI_BASE_URL}/chat/completions`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${AI_API_KEY}`
      },
      body: JSON.stringify({
        model: model || DEFAULT_MODEL,
        messages,
        temperature: temperature || 0.1,
      })
    });

    const data = await response.json();
    
    if (!response.ok) {
      console.error('[Proxy] SiliconFlow Error Response:', JSON.stringify(data, null, 2));
      return res.status(response.status).json(data);
    }

    res.json(data);
  } catch (error) {
    console.error('Proxy Error:', error);
    res.status(500).json({ error: { message: 'Proxy server error' } });
  }
});

app.listen(PORT, () => {
  console.log(`Proxy server running on http://localhost:${PORT}`);
});
