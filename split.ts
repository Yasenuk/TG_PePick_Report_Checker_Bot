import * as XLSX from 'xlsx';
import { iron } from './products-iron';
import { products } from './products-n';

// ─────────────────────────── налаштування ───────────────────────────

/** Залізо дорожче за цю суму (грн) - окремим файлом, інакше йде в Набори. */
export const IRON_LIMIT_UAH = 4800;
/** Ароми з цих наборів - в Mood_Duck.xlsx. Компоненти до них лишаються в Наборах. */
const MOOD_DUCK_GROUP = /^MOOD DUCK (10|30)ml$/i;

const IRON_CFG: Record<string, { name: string; min_count: number }> = iron;
const N_CFG: Record<string, { name: string }> = products;

// ─────────────────────────── типи ───────────────────────────

type Cell = string | number | boolean | null | undefined;
type Bucket = 'iron' | 'sets' | 'moodDuck';

interface Line {
  bucket: Bucket;
  name: string; // назва з конфіга (BAS) або з екселя, якщо в конфігу нема
  qty: number;
  price: number;
}

export interface OutFile {
  filename: string;
  buffer: Buffer;
}

// ─────────────────────────── утиліти ───────────────────────────

const clean = (v: Cell): string => String(v ?? '').replace(/\s+/g, ' ').trim();

function toNumber(v: Cell): number | null {
  if (v === null || v === '') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = String(v).replace(/[\s ]/g, '').replace(',', '.');
  const n = Number(s);
  return s !== '' && Number.isFinite(n) ? n : null;
}

/** "Chaser F/P 10ml (тільки набором)\nРозпродаж !!!" → "Chaser F/P 10ml" - так само, як ключі в products-n.ts */
const groupKey = (raw: Cell): string => clean((String(raw ?? '').split('\n')[0] ?? '').replace(/\(.*?\)/g, ''));

const rowsOf = (ws: XLSX.WorkSheet | undefined): Cell[][] =>
  !ws ? [] : XLSX.utils.sheet_to_json<Cell[]>(ws, { header: 1, raw: true, defval: null, blankrows: true });

/** Курс з шапки заліза ("Курс USD" … 46.5) - на випадок, якщо формули гривневої ціни не пораховані. */
function findRate(rows: Cell[][], upTo: number): number | null {
  for (const row of rows.slice(0, upTo)) {
    const i = (row ?? []).findIndex((c) => /курс\s*usd/i.test(String(c ?? '')));
    if (i < 0) continue;
    for (const c of row.slice(i + 1)) {
      const n = toNumber(c);
      if (n) return n;
    }
  }
  return null;
}

// ─────────────────────────── парсинг ───────────────────────────

function parse(src: string | Buffer) {
  const wb = typeof src === 'string' ? XLSX.readFile(src) : XLSX.read(src, { type: 'buffer' });
  const lines: Line[] = [];
  const rounded: string[] = [];
  const unknown: string[] = [];

  for (const sheetName of wb.SheetNames) {
    if (/кошик/i.test(sheetName)) continue;
    const isIron = /залізо/i.test(sheetName);
    const rows = rowsOf(wb.Sheets[sheetName]);

    const hIdx = rows.findIndex((r) => clean(r?.[0] ?? null) === 'Номенклатура');
    if (hIdx < 0) continue;
    const header = (rows[hIdx] ?? []).map(clean);

    const firstPriceCol = header.findIndex((h) => /^ціна/i.test(h));
    const sumCol = header.findIndex((h) => /^сума/i.test(h));
    if (firstPriceCol < 0 || sumCol < 0) continue;

    const uahCol = header.findIndex((h) => /^ціна.*(грн|гривн)/i.test(h));
    const usdCol = header.findIndex((h) => /^ціна.*usd/i.test(h));
    const priceCol = uahCol >= 0 ? uahCol : firstPriceCol;
    const rate = usdCol >= 0 ? findRate(rows, hIdx) : null;

    const qtyCols = header
      .map((label, i) => ({ label, i }))
      .filter(({ label, i }) => i > firstPriceCol && i < sumCol && label !== '' && !/^(ціна|сума)/i.test(label))
      .map(({ i }) => i);

    let group = '';
    for (let r = hIdx + 1; r < rows.length; r++) {
      const row = rows[r] ?? [];
      const name = clean(row[0]);
      if (!name) continue;

      if (clean(row[1]) === 'Ціна набору:') { group = groupKey(row[0]); continue; }

      let price = toNumber(row[priceCol]);
      if (price === null && usdCol >= 0 && rate) {
        const usd = toNumber(row[usdCol]);
        if (usd !== null) price = usd * rate;
      }
      // заголовки розділів ("Компоненти", "Підсилювачі Chaser", "Пристрої OXVA") - без ціни, групу скидаємо
      if (price === null) { group = ''; continue; }

      const qty = qtyCols.reduce((s, i) => s + Math.max(0, toNumber(row[i]) ?? 0), 0);
      if (!qty) continue;

      if (isIron) {
        const cfg = IRON_CFG[name];
        if (!cfg) unknown.push(`${sheetName}!${r + 1}  ${name}`);
        const pack = cfg?.min_count ?? 0;
        const finalQty = pack > 0 ? Math.ceil(qty / pack) * pack : qty;
        if (finalQty !== qty) rounded.push(`${name}: ${qty} → ${finalQty} (уп. ${pack} шт)`);
        lines.push({ bucket: 'iron', name: cfg?.name ?? name, qty: finalQty, price });
        continue;
      }

      const cfg = (group && N_CFG[`${group} ${name}`]) || N_CFG[name];
      if (!cfg) unknown.push(`${sheetName}!${r + 1}  ${group ? group + ' - ' : ''}${name}`);
      lines.push({
        bucket: MOOD_DUCK_GROUP.test(group) ? 'moodDuck' : 'sets',
        name: cfg?.name ?? (group ? `${group} ${name}` : name),
        qty,
        price,
      });
    }
  }
  return { lines, rounded, unknown };
}

// ─────────────────────────── вихідні файли ───────────────────────────

/** Однакові назви (компоненти з різних листів) сумуємо, порядок - як в екселі. */
function merge(lines: Line[]): [string, number][] {
  const m = new Map<string, number>();
  for (const l of lines) m.set(l.name, (m.get(l.name) ?? 0) + l.qty);
  return [...m.entries()];
}

function toXlsx(sheetName: string, items: [string, number][]): Buffer {
  const ws = XLSX.utils.aoa_to_sheet([['Номенклатура', 'Кількість', 'Ціна'], ...items.map(([n, q]) => [n, q, 0])]);
ws['!cols'] = [{ wch: Math.max(14, ...items.map(([n]) => n.length)) + 2 }, { wch: 10 }, { wch: 8 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
}

const money = (n: number) => n.toLocaleString('uk-UA', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export function splitOrder(src: string | Buffer): { files: OutFile[]; summary: string } {
  const { lines, rounded, unknown } = parse(src);
  if (!lines.length) throw new Error('У замовленні не знайдено жодного рядка з кількістю');

  const ironLines = lines.filter((l) => l.bucket === 'iron');
  const ironSum = ironLines.reduce((s, l) => s + l.qty * l.price, 0);
  const ironSeparate = ironSum > IRON_LIMIT_UAH;

  const groups: { filename: string; items: [string, number][] }[] = [
    { filename: 'Залізо.xlsx', items: ironSeparate ? merge(ironLines) : [] },
    {
      filename: 'Набори.xlsx',
      items: merge([...(ironSeparate ? [] : ironLines), ...lines.filter((l) => l.bucket === 'sets')]),
    },
    { filename: 'Mood_Duck.xlsx', items: merge(lines.filter((l) => l.bucket === 'moodDuck')) },
  ].filter((g) => g.items.length);

  const files = groups.map((g) => ({ filename: g.filename, buffer: toXlsx(g.filename.replace('.xlsx', ''), g.items) }));

  let summary = '';
  for (const g of groups) {
    const total = g.items.reduce((s, [, q]) => s + q, 0);
    summary += `📄 ${g.filename}: ${g.items.length} поз., ${total} шт\n`;
  }
  if (ironLines.length) {
    summary += `\n🔩 Залізо: ${money(ironSum)} грн → ${ironSeparate ? 'окремим файлом' : `≤ ${IRON_LIMIT_UAH} грн, лишив у Наборах`}\n`;
  }
  if (rounded.length) summary += `\n📦 Округлив до пачок:\n${rounded.map((s) => `   ${s}`).join('\n')}\n`;
  if (unknown.length) {
    summary += `\n⚠️ Нема в конфігу (лишив назву з екселя):\n${unknown.map((s) => `   ${s}`).join('\n')}\n`;
  }
  return { files, summary: summary.trim() };
}
