import * as XLSX from 'xlsx';

// ─────────────────────────── типи ───────────────────────────

interface OrderLine {
  sheet: string;
  row: number;
  group: string;
  name: string;
  variant: string;
  price: number;
  qty: number;
}

interface InvoiceLine {
  row: number;
  name: string;
  qty: number;
  price: number | null;
  sum: number | null;
}

type Cell = string | number | boolean | null | undefined;
type Row = Cell[];

// ─────────────────────────── утиліти ───────────────────────────

const VOLUME_TOKEN = /^\d+(\.\d+)?(ml|мл|g|г)$/;

function toNumber(v: Cell): number | null {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = String(v).replace(/[\s\u00a0]/g, '').replace(',', '.');
  const n = Number(s);
  return s !== '' && Number.isFinite(n) ? n : null;
}

function normalize(s: string): string {
  return s
    .toLowerCase()
    .replace(/[’'`]/g, '')
    .replace(/(\d),(\d)/g, '$1.$2')
    .replace(/[^\p{L}\p{N}.]+/gu, ' ')
    .trim();
}

const tokenize = (s: string): string[] => normalize(s).split(' ').filter(Boolean);
const uniq = <T,>(a: T[]): T[] => [...new Set(a)];
const money = (n: number): string => n.toLocaleString('uk-UA', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

function median(xs: number[]): number {
  if (!xs.length) return 0;
  const s = [...xs].sort((a, b) => a - b);
  const m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2;
}

const rowsOf = (ws: XLSX.WorkSheet | undefined): Row[] =>
  !ws ? [] : XLSX.utils.sheet_to_json<Row>(ws, { header: 1, raw: true, defval: null, blankrows: true });

const openWb = (src: string | Buffer) =>
  typeof src === 'string' ? XLSX.readFile(src) : XLSX.read(src, { type: 'buffer' });

export type FileKind = 'order' | 'invoice';

export function detectKind(src: string | Buffer): FileKind | null {
  const wb = openWb(src);
  if (wb.SheetNames.some((n) => /кошик/i.test(n))) return 'order';

  const hasInvoiceHeader = rowsOf(wb.Sheets[wb.SheetNames[0] ?? '']).some(
    (r) =>
      (r ?? []).some((c) => String(c ?? '').trim() === '№') &&
      (r ?? []).some((c) => /кіл|кол-?во|количе/i.test(String(c ?? ''))),
  );
  if (hasInvoiceHeader) return 'invoice';

  const hasPriceHeader = wb.SheetNames.some((n) =>
    rowsOf(wb.Sheets[n]).some((r) => String(r?.[0] ?? '').trim() === 'Номенклатура'),
  );
  return hasPriceHeader ? 'order' : null;
}

// ─────────────────────────── парсинг замовлення ───────────────────────────

export function parseOrder(file: string | Buffer): OrderLine[] {
  const wb = openWb(file);
  const out: OrderLine[] = [];

  for (const sheetName of wb.SheetNames) {
    if (/кошик/i.test(sheetName)) continue;
    const rows = rowsOf(wb.Sheets[sheetName]);

    const hIdx = rows.findIndex((r) => String(r?.[0] ?? '').trim() === 'Номенклатура');
    if (hIdx < 0) continue;

    const header = (rows[hIdx] ?? []).map((c) => String(c ?? '').trim());

    // перша колонка "Ціна*" - межа для пошуку кількостей
    const firstPriceCol = header.findIndex((h) => /^ціна/i.test(h));
    const sumCol = header.findIndex((h) => /^сума/i.test(h));
    if (firstPriceCol < 0 || sumCol < 0) continue;

    // якщо є і USD, і гривня - беремо гривню, накладна в грн
    const uahCol = header.findIndex((h) => /^ціна.*(грн|гривн)/i.test(h));
    const priceCol = uahCol >= 0 ? uahCol : firstPriceCol;

    // кількості: все між першою "Ціна*" і першою "Сума*", крім самих Ціна/Сума
    const qtyCols = header
      .map((label, i) => ({ label, i }))
      .filter(({ label, i }) => i > firstPriceCol && i < sumCol && label !== '' && !/^(ціна|сума)/i.test(label));

    let group = '';
    for (let r = hIdx + 1; r < rows.length; r++) {
      const row = rows[r] ?? [];
      const name = String(row[0] ?? '').replace(/\s+/g, ' ').trim();

      if (String(row[1] ?? '').trim() === 'Ціна набору:') { group = name; continue; }
      if (/^компоненти$/i.test(name)) { group = ''; continue; }

      const price = toNumber(row[priceCol]);
      if (!name || price === null) continue;

      for (const { label, i } of qtyCols) {
        const qty = toNumber(row[i]);
        if (!qty) continue;
        out.push({ sheet: sheetName, row: r + 1, group, name, variant: label, price, qty });
      }
    }
  }
  if (!out.length) throw new Error('У замовленні не знайдено жодного рядка з кількістю - перевір структуру файлу');

  return out;
}

// ─────────────────────────── парсинг накладної з BAS ───────────────────────────

export function parseInvoice(file: string | Buffer): { lines: InvoiceLine[]; total: number | null } {
  const wb = openWb(file);
  const rows = rowsOf(wb.Sheets[wb.SheetNames[0] ?? '']);

  const hIdx = rows.findIndex(
    (r) =>
      (r ?? []).some((c) => String(c ?? '').trim() === '№') &&
      (r ?? []).some((c) => /кіл|кол-?во|количе/i.test(String(c ?? ''))),
  );
  if (hIdx < 0) throw new Error('Не знайшов шапку таблиці в накладній (очікую рядок з "№" та "Кіл-ть")');

  const head = (rows[hIdx] ?? []).map((c) => String(c ?? '').trim());
  const col = (re: RegExp) => head.findIndex((c) => re.test(c));
  const numCol = head.indexOf('№');
  const nameCol = col(/товар|номенклатур|найменув/i);
  const qtyCol = col(/кіл|кол-?во|количе/i);
  const priceCol = col(/^ціна|^цена/i);
  const sumCol = col(/^сума|^сумма/i);

  const lines: InvoiceLine[] = [];
  let total: number | null = null;

  for (let r = hIdx + 1; r < rows.length; r++) {
    const row = rows[r] ?? [];
    const joined = row.map((c) => String(c ?? '')).join(' ');

    if (/разом|итого|всього/i.test(joined)) {
      const nums = row.map(toNumber).filter((n): n is number => n !== null);
      if (nums.length && total === null) total = nums[nums.length - 1] ?? null;
      continue;
    }

    const idx = toNumber(row[numCol]);
    const name = String(row[nameCol] ?? '').replace(/\s+/g, ' ').trim();
    const qty = toNumber(row[qtyCol]);
    if (idx === null || !name || qty === null) continue;

    lines.push({ row: r + 1, name, qty, price: toNumber(row[priceCol]), sum: toNumber(row[sumCol]) });
  }
  return { lines, total };
}

// ─────────────────────────── зіставлення позицій ───────────────────────────

/** Токени, за якими шукаємо позицію в накладній. */
function orderTokens(l: OrderLine): string[] {
  const isComponent = /^(гліцерин|нікобустер|никобустер)/i.test(l.name);
  // з назви набору беремо тільки бренд: обʼєм набору (30ml) ≠ обʼєм ароматизатора (12мл)
  const brand = isComponent
    ? []
    : tokenize(l.group.split(/[\n(]/)[0] ?? '').filter((t) => !VOLUME_TOKEN.test(t) && t !== 'ml');
  return uniq([...brand, ...tokenize(l.name)]);
}

interface Match { name: string; score: number; extra: number }

const MIN_SCORE = 0.6;   // мінімальна схожість назв
const MIN_MARGIN = 0.15; // наскільки переможець має відірватись від другого місця

function bestMatch(tokens: string[], candidates: Map<string, string[]>): Match | null {
  const scored: Match[] = [];
  for (const [name, basTokens] of candidates) {
    const set = new Set(basTokens);
    const hit = tokens.filter((t) => set.has(t)).length;
    scored.push({ name, score: tokens.length ? hit / tokens.length : 0, extra: basTokens.length - hit });
  }
  scored.sort((a, b) => b.score - a.score || a.extra - b.extra);
  const [best, second] = scored;
  if (!best || best.score < MIN_SCORE) return null;
  if (second && best.score - second.score < MIN_MARGIN && best.extra >= second.extra) return null;
  return best;
}

// ─────────────────────────── звірка ───────────────────────────

interface Bucket {
  orderQty: number;
  orderLines: OrderLine[];
  invQty: number;
  invLines: InvoiceLine[];
}

export function compare(order: OrderLine[], invoice: InvoiceLine[]) {
  const candidates = new Map<string, string[]>();
  for (const l of invoice) if (!candidates.has(l.name)) candidates.set(l.name, tokenize(l.name));

  const buckets = new Map<string, Bucket>();
  const bucket = (name: string): Bucket => {
    if (!buckets.has(name)) buckets.set(name, { orderQty: 0, orderLines: [], invQty: 0, invLines: [] });
    return buckets.get(name)!;
  };
  for (const l of invoice) {
    const b = bucket(l.name);
    b.invQty += l.qty;
    b.invLines.push(l);
  }

  const missing: OrderLine[] = [];
  for (const l of order) {
    const m = bestMatch(orderTokens(l), candidates);
    if (!m) { missing.push(l); continue; }
    const b = bucket(m.name);
    b.orderQty += l.qty;
    b.orderLines.push(l);
  }

  const extra = [...buckets.entries()].filter(([, b]) => b.orderLines.length === 0);
  const qtyDiff = [...buckets.entries()].filter(([, b]) => b.orderLines.length > 0 && b.orderQty !== b.invQty);

  // ціни: прайс vs накладна
  const priced = [...buckets.entries()]
    .filter(([, b]) => b.orderLines.length > 0 && b.invLines.some((l) => l.price !== null))
    .map(([name, b]) => {
      const listPrice = b.orderLines[0]!.price; // filter вище гарантує, що рядок є
      const actual = b.invLines.find((l) => l.price !== null)!.price!;
      const prices = uniq(b.invLines.map((l) => l.price));
      return { name, listPrice, actual, discount: 1 - actual / listPrice, mixed: prices.length > 1 };
    });
  const med = median(priced.map((p) => p.discount));

  // нікобустер: 50mg проти Strong/65мг
  const variantWarn = order.filter((l) => {
    if (!/нікобустер|никобустер/i.test(l.name)) return false;
    const strongCol = /strong|65|60/i.test(l.variant);
    const strongItem = /strong|65мг|60мг/i.test(l.name);
    return strongCol !== strongItem;
  });

  // розбивка по листах (= пули знижок). Якщо одна номенклатура прийшла з кількох
  // листів (гліцерин STEAMPUFF: Punch + Lucky) - суму накладної ділимо пропорційно кількості.
  const pools = new Map<string, { list: number; inv: number }>();
  const pool = (name: string) => {
    if (!pools.has(name)) pools.set(name, { list: 0, inv: 0 });
    return pools.get(name)!;
  };
  for (const b of buckets.values()) {
    if (!b.orderLines.length) continue;
    const invSum = b.invLines.reduce((s, l) => s + (l.sum ?? (l.price ?? 0) * l.qty), 0);
    for (const ol of b.orderLines) {
      const p = pool(ol.sheet);
      p.list += ol.qty * ol.price;
      p.inv += b.orderQty ? invSum * (ol.qty / b.orderQty) : 0;
    }
  }

  const orderQty = order.reduce((s, l) => s + l.qty, 0);
  const orderSum = order.reduce((s, l) => s + l.qty * l.price, 0);
  const invQty = invoice.reduce((s, l) => s + l.qty, 0);
  const invSum = invoice.reduce((s, l) => s + (l.sum ?? 0), 0);

  return { missing, extra, qtyDiff, priced, med, variantWarn, pools, orderQty, orderSum, invQty, invSum };
}

// ─────────────────────────── звіт ───────────────────────────

export function report(orderFile: string | Buffer, invoiceFile: string | Buffer): { result: string; problems: number } {
  const order = parseOrder(orderFile);
  const { lines: invoice, total } = parseInvoice(invoiceFile);
  const r = compare(order, invoice);
  let problems = 0;
  let result = `\nЗамовлення: ${order.length} рядків  →  Накладна: ${invoice.length} рядків\n`;

  if (r.missing.length) {
    problems += r.missing.length;
    result += `❌ Є в замовленні, НЕМА в накладній: ${r.missing.length} рядків\n`;
    for (const l of r.missing) result += `   ${l.sheet}!${l.row}  ${l.group} - ${l.name}  ×${l.qty}`;
    console.log();
  }

  if (r.extra.length) {
    problems += r.extra.length;
    result += `❌ Є в накладній, НЕМА в замовленні: ${r.extra.length} рядків\n`;
    for (const [name, b] of r.extra) result += `   рядок ${b.invLines[0]?.row}  ${name}  ×${b.invQty}\n`;
    console.log();
  }

  if (r.qtyDiff.length) {
    problems += r.qtyDiff.length;
    result += `⚠️  Кількість не збігається: ${r.qtyDiff.length} рядків\n`;
    for (const [name, b] of r.qtyDiff) {
      const src = b.orderLines.map((l) => `${l.sheet}!${l.row}`).join(', ');
      result += `   ${name}: замовлення ${b.orderQty} → накладна ${b.invQty}   (${src})\n`;
    }
    console.log();
  }

  if (r.variantWarn.length) {
    problems += r.variantWarn.length;
    result += `⚠️  Колонка кількості не відповідає міцності нікобустера: ${r.variantWarn.length} рядків\n`;
    for (const l of r.variantWarn) result += `   ${l.sheet}!${l.row}  ${l.name}  ← колонка "${l.variant}"\n`;
    console.log();
  }

  result += `💸 Ціни (медіанна знижка по документу ${(r.med * 100).toFixed(1)}%):\n`;
  const byPrice = new Map<string, typeof r.priced>();
  for (const p of r.priced) {
    const k = `${p.listPrice}|${p.actual}`;
    byPrice.set(k, [...(byPrice.get(k) ?? []), p]);
  }
  const groups = [...byPrice.values()].sort(
    (a, b) => Math.abs(b[0]!.discount - r.med) - Math.abs(a[0]!.discount - r.med),
  );
  for (const g of groups) {
    const p = g[0];
    if (!p) continue;
    const odd = p.discount < 0 || Math.abs(p.discount - r.med) > 0.1;
    const flag = p.discount < 0 ? '🔴 ДОРОЖЧЕ ПРАЙСУ' : odd ? '🔴 вибивається   ' : '                 ';
    const mixed = g.some((x) => x.mixed) ? '  ⚠️ різні ціни на одну позицію в накладній' : '';
    const names = g.length === 1 ? p.name : `${p.name} + ще ${g.length - 1}`;
    const discount:number = Number((p.discount * 100).toFixed(1).padStart(6));
    result += (discount !== 0
      ? `   ${flag}${discount}%  ${money(p.listPrice)} → ${money(p.actual)}  (${g.length} поз.)  ${names}${mixed}\n`
      : '');
  }

  result += `\n🧺 По листах (пули знижок):\n`;
  const poolRows = [...r.pools.entries()].map(([name, p]) => ({ name, ...p, disc: p.list ? 1 - p.inv / p.list : 0 }));
  const poolMed = median(poolRows.map((p) => p.disc));
  for (const p of poolRows.sort((a, b) => b.disc - a.disc)) {
    const odd = Math.abs(p.disc - poolMed) > 0.1 || p.disc < 0;
    result += `   ${odd ? '🔴' : '  '} ${(p.disc * 100).toFixed(2).padStart(6)}%  прайс ${money(p.list).padStart(10)} → накладна ${money(p.inv).padStart(10)}   ${p.name}\n`;
  }

  const qtyOk = r.orderQty === r.invQty;
  result += `\n📊 Контрольні суми\n`;
  result += `   Кількість:  замовлення ${r.orderQty}  |  накладна ${r.invQty}  ${qtyOk ? '✅' : '❌'}\n`;
  result += `   Сума:       прайс ${money(r.orderSum)}  |  накладна ${money(total ?? r.invSum)}\n`;
  const effDisc = r.orderSum ? (1 - r.invSum / r.orderSum) * 100 : NaN;
  result += `   Фактична знижка по документу: ${Number.isFinite(effDisc) ? effDisc.toFixed(2) + '%' : '-'}\n`;
  if (!qtyOk) problems++;

  result += problems === 0 ? '\n✅ Розбіжностей не знайдено.\n' : `\n⚠️  Знайдено ${problems} питань до документа.\n`;

  return { result, problems };
}
