import { executarEnvio, executarSemanal } from "./_envio.js";
import { sincronizarDrive } from "./_publicar.js";
import { hojeSaoPaulo } from "./_feriados.js";

// Chamado pelo Vercel Cron às 14h (vercel.json). A Vercel envia "Authorization: Bearer <CRON_SECRET>".
// Ordem: 1) lê a planilha do OneDrive (se ligado)  2) e-mail diário  3) resumo semanal (segundas).
export default async function handler(req, res) {
  const segredo = process.env.CRON_SECRET;
  if (!segredo || req.headers.authorization !== `Bearer ${segredo}`) {
    res.status(401).json({ erro: "Não autorizado." });
    return;
  }
  const hojeStr = hojeSaoPaulo();
  const saida = {};
  let falhou = false;
  const passo = async (nome, fn) => {
    try { saida[nome] = await fn(); } catch (e) { falhou = true; saida[nome] = { erro: e.message }; }
  };
  await passo("planilha", () => sincronizarDrive());
  await passo("diario", () => executarEnvio({ hojeStr }));
  await passo("semanal", () => executarSemanal({ hojeStr }));
  res.status(falhou ? 500 : 200).json(saida);
}
