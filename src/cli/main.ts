import { parseArgs } from 'node:util';
import { convert, generate } from './commands';

const usage = `使い方:
  pnpm quote generate <data.json> [--out <dir>]   データから .xlsx と .pdf を作る
  pnpm quote convert <file.xlsx> [--out <dir>]    Excel から .pdf を作る

  --out  出力先のフォルダ（省略時: out）`;

const { positionals, values } = parseArgs({
  allowPositionals: true,
  options: { out: { type: 'string', default: 'out' }, help: { type: 'boolean', short: 'h' } },
});
const [command, input] = positionals;

const commands = { generate, convert };
if (values.help || !input || !(command === 'generate' || command === 'convert')) {
  console.log(usage);
  process.exit(values.help ? 0 : 1);
}

const result = await commands[command](input, values.out);
if (result.success) {
  for (const file of result.files) console.log(`作成しました: ${file}`);
} else {
  console.error('エラーがあります:');
  for (const error of result.errors) console.error(`  - ${error}`);
  process.exit(1);
}
