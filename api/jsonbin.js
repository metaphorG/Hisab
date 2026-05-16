const JSONBIN_BASE = "https://api.jsonbin.io/v3/b";

module.exports = async function handler(req, res) {
  const apiKey = process.env.JSONBIN_API_KEY;
  const binId = process.env.JSONBIN_BIN_ID;

  res.setHeader("Cache-Control", "no-store");

  if (!apiKey || !binId) {
    res.status(501).json({ error: "JSONBin is not configured. Set JSONBIN_API_KEY and JSONBIN_BIN_ID in Vercel." });
    return;
  }

  if (req.method === "GET") {
    const response = await fetch(`${JSONBIN_BASE}/${binId}/latest`, {
      headers: { "X-Master-Key": apiKey },
    });
    const payload = await response.json();
    res.status(response.status).json(payload.record || payload);
    return;
  }

  if (req.method === "PUT") {
    const response = await fetch(`${JSONBIN_BASE}/${binId}`, {
      method: "PUT",
      headers: {
        "Content-Type": "application/json",
        "X-Master-Key": apiKey,
      },
      body: JSON.stringify(req.body),
    });
    const payload = await response.json();
    res.status(response.status).json(payload);
    return;
  }

  res.setHeader("Allow", "GET, PUT");
  res.status(405).json({ error: "Method not allowed" });
};
