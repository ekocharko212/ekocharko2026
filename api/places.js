// Proxy aman ke Google Places API (Nearby Search).
// MAPS_API_KEY dibaca dari Environment Variables Vercel, tidak pernah
// dikirim ke browser.

const TYPE_MAP = {
  makan: "restaurant",
  restoran: "restaurant",
  restaurant: "restaurant",
  laper: "restaurant",
  lapar: "restaurant",
  kuliner: "restaurant",
  toilet: "toilet",
  wc: "toilet",
  mesjid: "mosque",
  masjid: "mosque",
  mushola: "mosque",
  spbu: "gas_station",
  pom: "gas_station",
  bensin: "gas_station",
  atm: "atm",
  bank: "bank",
  halte: "bus_station",
  bus: "bus_station",
  hotel: "lodging",
  penginapan: "lodging",
  rumahsakit: "hospital",
  klinik: "hospital"
};

function haversineDistance(lat1, lng1, lat2, lng2) {
  const R = 6371000;
  const toRad = (deg) => (deg * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLng = toRad(lng2 - lng1);
  const a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

module.exports = async (req, res) => {
  try {
    const apiKey = process.env.MAPS_API_KEY;
    const params = req.method === "POST" ? req.body || {} : req.query || {};
    const { lat, lng, keyword = "", radius = 2000 } = params;

    if (!lat || !lng) {
      res.status(400).json({ success: false, message: "lat dan lng wajib diisi.", results: [] });
      return;
    }

    if (!apiKey) {
      res.status(200).json({
        success: false,
        message: "MAPS_API_KEY belum diset di Environment Variables Vercel.",
        results: []
      });
      return;
    }

    const placeType = TYPE_MAP[String(keyword).toLowerCase()] || "point_of_interest";
    const url =
      "https://maps.googleapis.com/maps/api/place/nearbysearch/json" +
      `?location=${encodeURIComponent(`${lat},${lng}`)}` +
      `&radius=${encodeURIComponent(radius)}` +
      `&type=${encodeURIComponent(placeType)}` +
      `&key=${apiKey}`;

    const r = await fetch(url);
    const data = await r.json();

    if (data.status !== "OK" && data.status !== "ZERO_RESULTS") {
      res.status(200).json({ success: false, message: "Places API error: " + data.status, results: [] });
      return;
    }

    const results = (data.results || [])
      .slice(0, 5)
      .map((place) => {
        const pLat = place.geometry.location.lat;
        const pLng = place.geometry.location.lng;
        return {
          nama: place.name,
          alamat: place.vicinity || "",
          lat: pLat,
          lng: pLng,
          rating: place.rating || null,
          buka_sekarang: place.opening_hours ? place.opening_hours.open_now : null,
          place_id: place.place_id,
          jarak_meter: Math.round(haversineDistance(Number(lat), Number(lng), pLat, pLng))
        };
      })
      .sort((a, b) => a.jarak_meter - b.jarak_meter);

    res.status(200).json({ success: true, type_used: placeType, results });
  } catch (err) {
    res.status(200).json({ success: false, message: err.message, results: [] });
  }
};
