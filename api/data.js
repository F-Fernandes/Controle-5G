import { upstashGet, upstashSet } from "./_upstash.js";
import { dispararAlertaImediato } from "./_publicar.js";

const CHAVE = "fibra5g:data";

export default async function handler(req, res) {
  try {
    if (req.method === "GET") {
      const valor = await upstashGet(CHAVE);
      res.status(200).json({ value: valor });
      return;
    }
    if (req.method === "POST") {
      const body = typeof req.body === "string" ? JSON.parse(req.body) : req.body;
      const valor = body && body.value;
      if (typeof valor !== "string") {
        res.status(400).json({ erro: "Campo 'value' (string) é obrigatório." });
        return;
      }
      const anterior = await upstashGet(CHAVE);
      await upstashSet(CHAVE, valor);
      // Planilha nova publicada: avisa só o que é novidade (se o alerta imediato estiver ligado).
      const alerta = await dispararAlertaImediato(anterior, valor);
      res.status(200).json({ ok: true, alerta });
      return;
    }
    res.status(405).json({ erro: "Método não suportado." });
  } catch (e) {
    res.status(500).json({ erro: e.message });
  }
}
