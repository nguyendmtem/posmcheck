module.exports = async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ ok: false, error: 'Method not allowed' });
  }

  const scriptUrl = process.env.APPS_SCRIPT_URL;
  if (!scriptUrl || !/^https:\/\/script\.google\.com\/macros\/s\//.test(scriptUrl)) {
    return res.status(500).json({ ok: false, error: 'Chưa cấu hình APPS_SCRIPT_URL trong Vercel Environment Variables.' });
  }

  try {
    const payload = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    if (!payload || typeof payload.fn !== 'string' || !Array.isArray(payload.args)) {
      return res.status(400).json({ ok: false, error: 'Yêu cầu API không hợp lệ.' });
    }

    let upstream = await fetch(scriptUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      redirect: 'manual'
    });
    // Apps Script ContentService may redirect its response to script.googleusercontent.com.
    // Fetch that one-time response URL server-side so the browser stays same-origin with Vercel.
    if ([301, 302, 303, 307, 308].includes(upstream.status)) {
      const location = upstream.headers.get('location');
      if (!location) throw new Error('Google Apps Script trả redirect nhưng thiếu địa chỉ đích.');
      upstream = await fetch(location, { method: 'GET', redirect: 'follow' });
    }
    const raw = await upstream.text();
    let data;
    try {
      data = JSON.parse(raw);
    } catch (_) {
      return res.status(502).json({ ok: false, error: 'Google Apps Script không trả JSON. Kiểm tra quyền triển khai Web App: Execute as me, access Anyone.' });
    }
    return res.status(200).json(data);
  } catch (error) {
    return res.status(502).json({ ok: false, error: error && error.message ? error.message : 'Không thể kết nối Google Apps Script.' });
  }
}
