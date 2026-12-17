import { sincronizarDrive } from "./_publicar.js";

// Cron da manhã (vercel.json): lê a planilha do OneDrive e publica se mudou.
export default async function handler(req, res) {
  const segredo = process.env.CRON_SECRET;
  if (!segredo || req.headers.authorization !== `Bearer ${segredo}`) {
    res.status(401).json({ erro: "Não autorizado." });
    return;
  }
  try {
    res.status(200).json(await sincronizarDrive());
  } catch (e) {
    res.status(500).json({ erro: e.message });
  }
}
