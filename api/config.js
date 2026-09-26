// Mengirim key Maps JavaScript API (untuk render peta) ke frontend.
// Key ini boleh terlihat di browser -- WAJIB dibatasi (HTTP referrer
// restriction) ke domain deploy Anda di Google Cloud Console.
module.exports = (req, res) => {
  res.status(200).json({
    mapsJsApiKey: process.env.MAPS_JS_API_KEY || ""
  });
};
