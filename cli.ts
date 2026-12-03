import { writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { report } from './check';
import { splitOrder } from './split';

const [cmd, ...args] = process.argv.slice(2);

if (cmd === 'split') {
  const [orderFile, outDir = '.'] = args;
  if (!orderFile) {
    console.error('Usage: npx tsx cli.ts split <замовлення.xlsx> [папка]');
    process.exit(2);
  }
  const { files, summary } = splitOrder(orderFile);
  mkdirSync(outDir, { recursive: true });
  for (const f of files) writeFileSync(join(outDir, f.filename), f.buffer);
  console.log(summary);
  process.exit(0);
}

const [orderFile, invoiceFile] = [cmd, ...args];
if (!orderFile || !invoiceFile) {
  console.error('Usage: npx tsx cli.ts <замовлення.xlsx> <накладна.xlsx>\n       npx tsx cli.ts split <замовлення.xlsx> [папка]');
  process.exit(2);
}
const { result, problems } = report(orderFile, invoiceFile);
console.log(result);
process.exit(problems ? 1 : 0);