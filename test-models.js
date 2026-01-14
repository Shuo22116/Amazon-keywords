import fetch from 'node-fetch';
import dotenv from 'dotenv';
dotenv.config();

async function listModels() {
  const API_KEY = process.env.AI_API_KEY;
  const response = await fetch('https://api.siliconflow.cn/v1/models', {
    headers: {
      'Authorization': `Bearer ${API_KEY}`
    }
  });
  const data = await response.json();
  console.log(JSON.stringify(data.data.map(m => m.id), null, 2));
}

listModels();
