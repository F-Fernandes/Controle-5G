import { executarEnvio } from "./_envio.js";
import { hojeSaoPaulo } from "./_feriados.js";

// Chamado pelo Vercel Cron (vercel.json). A Vercel envia "Authorization: Bearer <CRON_SECRET>".
export default async function handler(req, res) {
  const segredo = process.env.CRON_SECRET;
  if (!segredo || req.headers.authorization !== `Bearer ${segredo}`) {
    res.status(401).json({ erro: "Não autorizado." });
    return;
  }
  try {
    res.status(200).json(await executarEnvio({ hojeStr: hojeSaoPaulo() }));
  } catch (e) {
    res.status(500).json({ erro: e.message });
  }
}
