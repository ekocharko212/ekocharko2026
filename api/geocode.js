// Proxy aman ke Google Geocoding API.
// MAPS_API_KEY dibaca dari Environment Variables Vercel, tidak pernah
// dikirim ke browser.
module.exports = async (req, res) => {
  try {
    const apiKey = process.env.MAPS_API_KEY;
    const address = req.method === "POST" ? (req.body || {}).address : req.query.address;

    if (!address) {
      res.status(400).json({ success: false, message: "address wajib diisi." });
      return;
    }

    if (!apiKey) {
      res.status(200).json({ success: false, message: "MAPS_API_KEY belum diset di Environment Variables Vercel." });
      return;
    }

    const url =
      "https://maps.googleapis.com/maps/api/geocode/json" +
      `?address=${encodeURIComponent(address + ", IKN, Kalimantan Timur")}` +
      `&key=${apiKey}`;

    const r = await fetch(url);
    const data = await r.json();

    if (data.status !== "OK" || !data.results.length) {
      res.status(200).json({ success: false, message: "Lokasi tidak ditemukan." });
      return;
    }

    const loc = data.results[0].geometry.location;
    res.status(200).json({
      success: true,
      lat: loc.lat,
      lng: loc.lng,
      formatted_address: data.results[0].formatted_address
    });
  } catch (err) {
    res.status(200).json({ success: false, message: err.message });
  }
};
