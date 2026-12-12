// Vercel serverless function: POST /api/extract
const { handle } = require('../lib/extract');

module.exports = async (req, res) => {
  let body = req.body;
  if (typeof body === 'string') { try { body = JSON.parse(body); } catch { body = null; } }
  const [status, data] = await handle(req.method, req.headers, body);
  res.status(status).json(data);
};
