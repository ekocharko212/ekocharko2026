// Log percakapan untuk analisis pertanyaan yang paling sering ditanyakan.
// CATATAN: Vercel serverless functions stateless -- log ini HANYA muncul
// di Vercel function logs (Dashboard > Deployments > Functions), tidak
// disimpan permanen. Untuk penyimpanan permanen, sambungkan ke database
// (mis. Vercel Postgres/KV, Google Sheets API, Airtable, dst).
module.exports = async (req, res) => {
  try {
    const { userId, pertanyaan, jawaban } = req.body || {};
    console.log(
      "[chat-log]",
      new Date().toISOString(),
      "| user:", userId || "anonim",
      "| tanya:", pertanyaan || "",
      "| jawab:", jawaban || ""
    );
    res.status(200).json({ success: true });
  } catch (err) {
    res.status(200).json({ success: false, message: err.message });
  }
};
