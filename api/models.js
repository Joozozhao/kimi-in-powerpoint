// Vercel Serverless Function: 动态获取可用模型列表
const DEFAULT_BASE_URL = 'https://api.moonshot.cn/v1';

module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');

  if (req.method === 'OPTIONS') {
    return res.status(204).end();
  }

  try {
    let apiKey = '';
    let baseUrl = '';

    if (req.method === 'POST') {
      const body = typeof req.body === 'object' && req.body ? req.body : JSON.parse(req.body || '{}');
      apiKey = (body.apiKey || process.env.MOONSHOT_API_KEY || '').trim();
      baseUrl = (body.baseUrl || process.env.LLM_BASE_URL || DEFAULT_BASE_URL).trim();
    } else {
      apiKey = (process.env.MOONSHOT_API_KEY || '').trim();
      baseUrl = (process.env.LLM_BASE_URL || DEFAULT_BASE_URL).trim();
    }

    if (!apiKey) {
      return res.status(400).json({ error: '缺少 API Key' });
    }

    const isKimiCodingKey = apiKey.startsWith('sk-kimi-') || baseUrl.includes('kimi.com/coding');
    if (isKimiCodingKey && !baseUrl.includes('kimi.com/coding')) {
      baseUrl = 'https://api.kimi.com/coding/v1';
    }
    baseUrl = baseUrl.replace(/\/$/, '');

    const headers = {
      'Authorization': 'Bearer ' + apiKey
    };
    if (baseUrl.includes('kimi.com/coding') || isKimiCodingKey) {
      headers['User-Agent'] = 'claude-code/0.1.0';
    }

    const upstream = await fetch(baseUrl + '/models', {
      method: 'GET',
      headers
    });

    if (!upstream.ok) {
      const errData = await upstream.json().catch(() => ({}));
      const msg = errData?.error?.message || ('获取模型失败 (' + upstream.status + ')');
      return res.status(upstream.status).json({ error: msg });
    }

    const data = await upstream.json();
    const models = (data.data || []).map(m => ({
      id: m.id,
      name: m.id,
      created: m.created,
      owned_by: m.owned_by
    }));

    return res.status(200).json({
      data: models,
      isKimiCoding: isKimiCodingKey
    });
  } catch (e) {
    return res.status(500).json({ error: '服务器错误: ' + (e.message || String(e)) });
  }
};
