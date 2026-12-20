// Leitura da planilha no servidor (mesmas regras do dashboard) + download por link do OneDrive/SharePoint.
import * as XLSX from "xlsx";

function excelDateToStr(v) {
  if (v instanceof Date) {
    if (v.getFullYear() < 1950) return null;
    return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, "0")}-${String(v.getDate()).padStart(2, "0")}`;
  }
  return null;
}
function cleanAno(v) {
  if (v === null || v === undefined) return "Não informado";
  const s = String(v).trim();
  if (s === "" || s === "-") return "Não informado";
  const n = parseInt(parseFloat(s), 10);
  return isNaN(n) ? s : String(n);
}
function cleanTxt(v, def) {
  if (v === null || v === undefined) return def;
  const s = String(v).trim();
  return s === "" ? def : s;
}
function cleanNum(v) {
  const n = parseFloat(v);
  return isNaN(n) ? 0 : n;
}
// Índices de coluna (0 = A, 1 = B, ...) — usamos posição fixa em vez do nome do
// cabeçalho porque a planilha tem duas colunas chamadas "IDENTIFICDOR" (D e F),
// o que causaria uma sobrescrever a outra se lêssemos por nome.
const COL = {
  cid: 0, anel: 1, site: 2, ident: 3, mod: 6, ano: 7, cp: 8, cr: 9, sc: 10,
  compConstr: 11, ep: 13, er: 14, se: 15, ofE: 18, epo: 22, capex: 23, obs: 24, gab: 30, sdca: 36,
  qrm: 38, lanc: 40, meta: 41, etapa: 43, lat: 46, lon: 47, gabGap: 27,
};

function cleanCoord(v, tipo) {
  if (v === null || v === undefined || v === "") return null;
  let n = typeof v === "number" ? v : parseFloat(String(v).replace(",", ".").trim());
  if (!isFinite(n) || n === 0) return null;
  if (n > 0) n = -n; // São Paulo/Brasil: latitude e longitude negativas (corrige sinal digitado errado)
  if (tipo === "lat") return n >= -34 && n <= -1 ? n : null;
  return n >= -74 && n <= -34 ? n : null;
}

const norm = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toLowerCase();

// Sem nome de aba: usa a primeira. Com nome: procura a aba (sem diferenciar maiúsculas/acentos) ou avisa quais existem.
function escolherAba(workbook, aba) {
  const nomes = workbook.SheetNames || [];
  if (!aba || !String(aba).trim()) return nomes[0];
  const achada = nomes.find((n) => norm(n) === norm(aba));
  if (!achada) throw new Error(`Não encontrei a aba "${String(aba).trim()}" na planilha. Abas existentes: ${nomes.map((n) => `"${n}"`).join(", ")}.`);
  return achada;
}

function parseWorkbookToRows(workbook, aba) {
  const sheet = workbook.Sheets[escolherAba(workbook, aba)];
  const linhas = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
  const rows = [];
  linhas.slice(1).forEach((l) => {
    const site = l[COL.site];
    const cidade = l[COL.cid];
    if (!site && !cidade) return;
    rows.push({
      site: cleanTxt(site, ""),
      cid: cleanTxt(cidade, "Não informado"),
      anel: cleanTxt(l[COL.anel], "Não informado"),
      ident: cleanTxt(l[COL.ident], ""),
      ano: cleanAno(l[COL.ano]),
      epo: cleanTxt(l[COL.epo], "Não informado"),
      cp: excelDateToStr(l[COL.cp]),
      cr: excelDateToStr(l[COL.cr]),
      sc: l[COL.sc] || null,
      compConstr: cleanTxt(l[COL.compConstr], "Não informado"),
      ep: excelDateToStr(l[COL.ep]),
      er: excelDateToStr(l[COL.er]),
      se: l[COL.se] || null,
      lanc: cleanNum(l[COL.lanc]),
      qrm: cleanTxt(l[COL.qrm], "Não informado"),
      gab: cleanTxt(l[COL.gab], "Não informado"),
      mod: cleanTxt(l[COL.mod], "Não informado"),
      etapa: cleanTxt(l[COL.etapa], "Não informado"),
      ofE: cleanTxt(l[COL.ofE], ""),
      meta: cleanTxt(l[COL.meta], ""),
      sdca: cleanTxt(l[COL.sdca], "Não informado"),
      capex: cleanTxt(l[COL.capex], "Não informado"),
      obs: cleanTxt(l[COL.obs], ""),
      gabData: excelDateToStr(l[COL.gabGap]),
      lat: cleanCoord(l[COL.lat], "lat"),
      lon: cleanCoord(l[COL.lon], "lon"),
    });
  });
  return rows;
}

const LIMITE = 40 * 1024 * 1024;

function comDownload(u) {
  try {
    const x = new URL(u);
    x.searchParams.set("download", "1");
    return x.toString();
  } catch { return u; }
}

async function tentar(u) {
  const r = await fetch(u, { redirect: "follow", headers: { "User-Agent": "Mozilla/5.0 (compatible; Controle5G)" } });
  if (!r.ok) return { erro: `HTTP ${r.status}`, url: r.url };
  const buf = Buffer.from(await r.arrayBuffer());
  if (buf.length > LIMITE) return { erro: "arquivo muito grande", url: r.url };
  const xlsx = buf.length > 4 && buf[0] === 0x50 && buf[1] === 0x4b; // "PK" = arquivo .xlsx
  return { buf: xlsx ? buf : null, erro: xlsx ? null : "o link devolveu uma página e não o arquivo Excel", url: r.url };
}

// Baixa o .xlsx do link compartilhado e devolve as linhas já tratadas.
export async function baixarPlanilha(url, aba) {
  if (!/^https:\/\//i.test(url || "")) throw new Error("Cole o link completo (começando com https://).");
  let r = await tentar(url);
  if (!r.buf) r = await tentar(comDownload(r.url || url)) .then((x) => (x.buf ? x : r));
  if (!r.buf) throw new Error("Não consegui baixar o Excel por esse link: " + r.erro + ". Confira se o link é de 'qualquer pessoa com o link'.");
  const wb = XLSX.read(r.buf, { type: "buffer", cellDates: true });
  const rows = parseWorkbookToRows(wb, aba);
  if (rows.length < 10) throw new Error(`O arquivo baixado tem só ${rows.length} linha(s); confira o nome da aba e o link.`);
  return rows;
}
