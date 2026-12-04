const { setCors } = require('../lib/sheets');

module.exports = async function handler(req, res) {
  setCors(res);
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const apiKey = process.env.IMGBB_API_KEY;
    if (!apiKey) {
      return res.status(500).json({ success: false, error: 'IMGBB_API_KEY is not configured.' });
    }

    const { imageBase64, name } = req.body || {};
    if (!imageBase64) {
      return res.status(400).json({ success: false, error: 'Image data is missing.' });
    }

    // Strip data:image/...;base64, prefix if present
    const pureBase64 = imageBase64.replace(/^data:image\/\w+;base64,/, '');

    const params = new URLSearchParams();
    params.append('key', apiKey);
    params.append('image', pureBase64);
    if (name) params.append('name', name);

    const response = await fetch('https://api.imgbb.com/1/upload', {
      method: 'POST',
      body: params
    });

    const result = await response.json();
    if (!result.success) {
      return res.status(400).json({
        success: false,
        error: (result.error && result.error.message) || 'ImgBB upload failed'
      });
    }

    return res.status(200).json({
      success: true,
      url: result.data.url,
      displayUrl: result.data.display_url,
      thumbUrl: result.data.thumb ? result.data.thumb.url : result.data.url
    });
  } catch (err) {
    console.error('ImgBB Upload Error:', err);
    return res.status(500).json({ success: false, error: err.message });
  }
};
