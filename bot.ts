import 'dotenv/config';
import { Telegraf, Markup, type Context } from 'telegraf';
import { report, detectKind, type FileKind } from './check';
import { splitOrder } from './split';

const bot = new Telegraf(process.env.BOT_TOKEN!);

const TTL = 10 * 60_000;
const MAX_SIZE = 20 * 1024 * 1024; // ліміт Bot API на getFile

type Pending = Partial<Record<FileKind, Buffer>> & { at: number };
const pending = new Map<number, Pending>();

async function download(ctx: Context, fileId: string): Promise<Buffer> {
  const link = await ctx.telegram.getFileLink(fileId);
  const res = await fetch(link.href);
  if (!res.ok) throw new Error(`Telegram віддав ${res.status}`);
  return Buffer.from(await res.arrayBuffer());
}

async function send(ctx: Context, text: string) {
  if (text.length <= 3800) {
    const esc = text.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]!);
    await ctx.replyWithHTML(`<pre>${esc}</pre>`);
    return;
  }
  await ctx.replyWithDocument({ source: Buffer.from(text, 'utf8'), filename: 'report.txt' });
}

bot.on('document', async (ctx) => {
  const doc = ctx.message.document;

  try {
    if (!/\.xlsx?$/i.test(doc.file_name ?? '')) return void ctx.reply('Мені треба .xlsx');
    if ((doc.file_size ?? 0) > MAX_SIZE) return void ctx.reply('Файл важчий за 20 МБ, Bot API його не віддасть');

    const buf = await download(ctx, doc.file_id);
    const kind = detectKind(buf);
    if (!kind) return void ctx.reply(`Не розпізнав «${doc.file_name}» - це ні на замовлення, ні на накладну не схоже`);

    if (kind === 'order') {
      const { files, summary } = splitOrder(buf);
      await send(ctx, summary);
      for (const f of files) await ctx.replyWithDocument({ source: f.buffer, filename: f.filename });
    }

    const chatId = ctx.chat.id;
    const prev = pending.get(chatId);
    const state: Pending = prev && Date.now() - prev.at < TTL ? prev : { at: Date.now() };
    state[kind] = buf;
    state.at = Date.now();
    pending.set(chatId, state);

    if (!state.order || !state.invoice) {
      return void ctx.reply(kind === 'order' ? '📋 Якщо треба звірити - кидай накладну.' : '🧾 Накладну прийняв. Кидай замовлення.');
    }

    pending.delete(chatId);
    const { result, problems } = report(state.order, state.invoice);
    await send(ctx, `${problems === 0 ? '✅ Чисто' : `⚠️ Питань: ${problems}`}\n\n${result}`);
  } catch (e) {
    await ctx.reply(`💥 ${(e as Error).message}`);
  }
});

bot.command('reset', (ctx) => {
  pending.delete(ctx.chat.id);
  return ctx.reply('Скинув.');
});

bot.launch();
process.once('SIGINT', () => bot.stop('SIGINT'));
process.once('SIGTERM', () => bot.stop('SIGTERM'));