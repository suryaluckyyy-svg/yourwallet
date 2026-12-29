export default async function handler(req, res) {
  if (req.method !== 'POST') {
    return res.status(405).json({ success: false, error: 'Method not allowed' });
  }

  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : (req.body || {});
    const gasUrl = String(body.gasUrl || '').trim();
    if (!gasUrl || !gasUrl.startsWith('https://script.google.com/macros/s/')) {
      return res.status(400).json({ success: false, error: 'URL Google Apps Script (/exec) tidak valid.' });
    }

    const upstreamRes = await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        rpcFunction: body.rpcFunction,
        rpcArgs: body.rpcArgs || []
      }),
      redirect: 'follow'
    });

    const text = await upstreamRes.text();
    try {
      const json = JSON.parse(text);
      return res.status(200).json(json);
    } catch (parseErr) {
      return res.status(502).json({
        success: false,
        error: 'Respons Google Apps Script bukan JSON. Pastikan Kode.gs sudah di-update, Deploy Versi Baru, dan akses Web App disetel ke "Anyone (Siapa saja)".'
      });
    }
  } catch (err) {
    return res.status(500).json({ success: false, error: err.message });
  }
}
