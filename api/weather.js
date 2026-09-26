// Proxy ke API publik BMKG (prakiraan cuaca).
// Kode wilayah (adm4) di bawah contoh untuk area Sepaku/PPU (lokasi IKN).
// Sesuaikan dengan kode resmi terbaru dari https://data.bmkg.go.id/prakiraan-cuaca/
module.exports = async (req, res) => {
  try {
    const kodeWilayah = "64.09.05.2003";
    const r = await fetch(`https://api.bmkg.go.id/publik/prakiraan-cuaca?adm4=${kodeWilayah}`);

    if (!r.ok) {
      res.status(200).json({ success: false, message: "BMKG API tidak merespon, coba lagi nanti." });
      return;
    }

    const data = await r.json();
    res.status(200).json({ success: true, data });
  } catch (err) {
    res.status(200).json({ success: false, message: "Gagal ambil data cuaca: " + err.message });
  }
};
