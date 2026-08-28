// Vercel Serverless Function: Kimi in PowerPoint AI 助手代理
// 智能自适应 Moonshot 开放平台与 Kimi Coding 专线

const DEFAULT_BASE_URL = 'https://api.moonshot.cn/v1';
const DEFAULT_MODEL = 'kimi-k2-0905-preview';

module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');

  if (req.method === 'OPTIONS') {
    return res.status(204).end();
  }
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  try {
    const body = typeof req.body === 'object' && req.body ? req.body : JSON.parse(req.body || '{}');
    const { messages, temperature, stream = true } = body;
    let apiKey = (body.apiKey || process.env.MOONSHOT_API_KEY || '').trim();
    let baseUrl = (typeof body.baseUrl === 'string' && body.baseUrl.startsWith('http'))
      ? body.baseUrl.replace(/\/$/, '')
      : (process.env.LLM_BASE_URL || DEFAULT_BASE_URL).replace(/\/$/, '');
    let model = body.model || process.env.LLM_MODEL || DEFAULT_MODEL;

    if (!Array.isArray(messages) || messages.length === 0) {
      return res.status(400).json({ error: '缺少 messages 参数' });
    }
    if (!apiKey) {
      return res.status(400).json({
        error: '未配置 API Key。请在加载项「设置」页填写你的 Kimi API Key（保存在本地浏览器），或在服务端配置 MOONSHOT_API_KEY。'
      });
    }

    // 智能自适应：如果 Key 是 sk-kimi- 开头，自动切换到 Kimi Coding 端点与模型
    const isKimiCodingKey = apiKey.startsWith('sk-kimi-') || baseUrl.includes('kimi.com/coding');
    if (isKimiCodingKey) {
      if (!baseUrl.includes('kimi.com/coding')) {
        baseUrl = 'https://api.kimi.com/coding/v1';
      }
      if (model.startsWith('moonshot-') || model.startsWith('kimi-k2-')) {
        model = 'kimi-for-coding';
      }
    }

    const headers = {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + apiKey
    };

    // Kimi Coding 端点必须携带官方受认可的 User-Agent
    if (baseUrl.includes('kimi.com/coding') || isKimiCodingKey) {
      headers['User-Agent'] = 'claude-code/0.1.0';
    }

    const payload = {
      model,
      messages,
      stream: !!stream
    };

    // kimi-for-coding / coding 端点只接受默认 temperature
    if (!isKimiCodingKey && model !== 'kimi-for-coding' && typeof temperature === 'number') {
      payload.temperature = temperature;
    }

    const upstream = await fetch(baseUrl + '/chat/completions', {
      method: 'POST',
      headers,
      body: JSON.stringify(payload)
    });

    if (!upstream.ok) {
      const errData = await upstream.json().catch(() => ({}));
      const msg = errData?.error?.message || ('上游接口错误 (' + upstream.status + ')');
      return res.status(upstream.status).json({ error: msg });
    }

    // 处理流式输出
    if (stream && upstream.body) {
      res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
      res.setHeader('Cache-Control', 'no-cache, no-transform');
      res.setHeader('Connection', 'keep-alive');

      const reader = upstream.body.getReader ? upstream.body.getReader() : null;
      if (reader) {
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          res.write(Buffer.from(value));
        }
        return res.end();
      } else if (upstream.body.pipe) {
        return upstream.body.pipe(res);
      }
    }

    // 非流式输出
    const data = await upstream.json().catch(() => ({}));
    const content = data.choices?.[0]?.message?.content || '';
    return res.status(200).json({ content, model: data.model || model });
  } catch (e) {
    return res.status(500).json({ error: '服务器错误: ' + (e.message || String(e)) });
  }
};
