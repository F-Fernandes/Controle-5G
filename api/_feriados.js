// Feriados nacionais (fixos e móveis) + extras informados pelo master (formato AAAA-MM-DD).
function pascoa(ano) {
  const a = ano % 19, b = Math.floor(ano / 100), c = ano % 100;
  const d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const mes = Math.floor((h + l - 7 * m + 114) / 31), dia = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(Date.UTC(ano, mes - 1, dia));
}
const fmt = (d) => d.toISOString().slice(0, 10);
const somar = (d, n) => new Date(d.getTime() + n * 86400000);

export function feriadosNacionais(ano) {
  const p = pascoa(ano);
  const fixos = ["01-01", "04-21", "05-01", "09-07", "10-12", "11-02", "11-15", "11-20", "12-25"].map((x) => `${ano}-${x}`);
  return new Set([...fixos, fmt(somar(p, -48)), fmt(somar(p, -47)), fmt(somar(p, -2)), fmt(somar(p, 60))]); // carnaval (seg/ter), sexta santa, corpus christi
}

export function ehDiaUtil(hojeStr, extras = []) {
  const d = new Date(hojeStr + "T12:00:00Z");
  const dow = d.getUTCDay();
  if (dow === 0 || dow === 6) return { util: false, motivo: "fim de semana" };
  if (feriadosNacionais(d.getUTCFullYear()).has(hojeStr)) return { util: false, motivo: "feriado nacional" };
  if (extras.includes(hojeStr)) return { util: false, motivo: "feriado cadastrado" };
  return { util: true };
}

export function hojeSaoPaulo() {
  return new Intl.DateTimeFormat("en-CA", { timeZone: "America/Sao_Paulo", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
}
