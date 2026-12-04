#!/usr/bin/env node
import fs from 'node:fs/promises';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import { convertDocument } from './index.ts';
import type { DocumentSource } from './types.ts';

const usage = 'Usage: node src/cli.ts input.document.json --output output.xlsx [--layout output.layout.json] [--force]';

function parseArgs(argv: string[]) {
  if (argv.includes('--help') || argv.includes('-h')) return null;
  if (!argv.length || argv[0].startsWith('-')) throw new Error(usage);
  const input = path.resolve(argv[0]);
  let output: string | undefined, layout: string | undefined, force = false;
  for (let i = 1; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--force' && !force) { force = true; continue; }
    if (!['--output', '--layout'].includes(arg) || !argv[i + 1] || argv[i + 1].startsWith('--')) throw new Error(usage);
    const value = path.resolve(argv[++i]);
    if (arg === '--output' && output === undefined) output = value;
    else if (arg === '--layout' && layout === undefined) layout = value;
    else throw new Error(usage);
  }
  if (!output || path.extname(output).toLowerCase() !== '.xlsx') throw new Error('The output must have an .xlsx extension.');
  if (layout && path.extname(layout).toLowerCase() !== '.json') throw new Error('The layout output must have a .json extension.');
  const targets = [input, output, ...(layout ? [layout] : [])].map(p => process.platform === 'win32' ? p.toLowerCase() : p);
  if (new Set(targets).size !== targets.length) throw new Error('Input and output paths must be different.');
  return { input, output, layout, force };
}

async function assertOutput(pathname: string, force: boolean) {
  try { await fs.access(pathname); } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return;
    throw error;
  }
  if (!force) throw new Error(`Output already exists: ${pathname}. Use --force to replace it.`);
}

async function writeFile(pathname: string, data: Uint8Array | string, force: boolean) {
  await fs.mkdir(path.dirname(pathname), { recursive: true });
  const temporary = pathname + '.' + randomUUID() + '.tmp';
  try {
    await fs.writeFile(temporary, data, { flag: 'wx' });
    if (force) await fs.rename(temporary, pathname);
    else { await fs.copyFile(temporary, pathname, fs.constants.COPYFILE_EXCL); await fs.unlink(temporary); }
  } finally { await fs.unlink(temporary).catch(() => {}); }
}

try {
  const args = parseArgs(process.argv.slice(2));
  if (!args) console.log(usage);
  else {
    await assertOutput(args.output, args.force);
    if (args.layout) await assertOutput(args.layout, args.force);
    const input: unknown = JSON.parse((await fs.readFile(args.input, 'utf8')).replace(/^\uFEFF/, ''));
    if (!input || typeof input !== 'object' || Array.isArray(input) || !Array.isArray((input as DocumentSource).blocks)) throw new Error('Input must be a parsed document object with a blocks array.');
    const result = convertDocument(input as DocumentSource);
    await writeFile(args.output, result.xlsx, args.force);
    if (args.layout) await writeFile(args.layout, JSON.stringify(result.layout, null, 2), args.force);
    console.log(JSON.stringify({ output: args.output, units: result.layout.units.length, rows: result.layout.sheet.max_row, columns: result.layout.sheet.max_col, warnings: result.layout.warnings }, null, 2));
  }
} catch (error) {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
}
