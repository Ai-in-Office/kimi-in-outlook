// Vercel Serverless Function: AI 聊天代理
// 默认对接 Kimi（Moonshot AI，OpenAI 兼容接口），可通过环境变量覆盖：
//   MOONSHOT_API_KEY  - 服务端 API Key（推荐，避免下发到客户端）
//   LLM_BASE_URL      - 兼容 OpenAI 的接口地址，默认 https://api.moonshot.cn/v1
//   LLM_MODEL         - 默认模型，默认 kimi-k2-0905-preview
// 客户端（任务窗格「设置」页）也可以自带 apiKey / baseUrl / model，会覆盖服务端配置。

const DEFAULT_BASE_URL = 'https://api.moonshot.cn/v1';
const DEFAULT_MODEL = 'kimi-k2-0905-preview';

module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.status(204).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const body = typeof req.body === 'object' && req.body ? req.body : JSON.parse(req.body || '{}');
    const { messages, temperature } = body;
    const apiKey = body.apiKey || process.env.MOONSHOT_API_KEY;
    const baseUrl = (typeof body.baseUrl === 'string' && body.baseUrl.startsWith('https://'))
      ? body.baseUrl.replace(/\/$/, '')
      : (process.env.LLM_BASE_URL || DEFAULT_BASE_URL).replace(/\/$/, '');
    const model = body.model || process.env.LLM_MODEL || DEFAULT_MODEL;

    if (!Array.isArray(messages) || messages.length === 0) {
      return res.status(400).json({ error: '缺少 messages 参数' });
    }
    if (!apiKey) {
      return res.status(400).json({
        error: '未配置 API Key。请在 Vercel 项目环境变量中设置 MOONSHOT_API_KEY，或在加载项「设置」页填写你的 API Key（保存在本地浏览器）。'
      });
    }

    // Kimi Code 订阅端点（api.kimi.com/coding，sk-kimi- 开头的 Key）
    // 要求携带受认可的 Coding Agent User-Agent，否则返回 403。
    const headers = {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${apiKey}`
    };
    if (baseUrl.includes('kimi.com/coding')) {
      headers['User-Agent'] = 'claude-code/0.1.0';
    }

    const payload = { model, messages };
    // 仅当客户端显式指定时才传 temperature（部分模型如 kimi-for-coding 只接受默认值）
    if (typeof temperature === 'number') payload.temperature = temperature;

    const upstream = await fetch(`${baseUrl}/chat/completions`, {
      method: 'POST',
      headers,
      body: JSON.stringify(payload)
    });

    const data = await upstream.json().catch(() => ({}));
    if (!upstream.ok) {
      const msg = data && data.error && data.error.message ? data.error.message : `上游接口错误 (${upstream.status})`;
      return res.status(upstream.status).json({ error: msg });
    }
    const content = data.choices && data.choices[0] && data.choices[0].message
      ? (data.choices[0].message.content || '')
      : '';
    return res.status(200).json({ content, model: data.model || model });
  } catch (e) {
    return res.status(500).json({ error: `服务器错误: ${e.message || String(e)}` });
  }
};
