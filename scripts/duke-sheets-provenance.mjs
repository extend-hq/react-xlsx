import { createHash } from 'node:crypto';
import { readFileSync, readdirSync } from 'node:fs';
export const upstream = { repository: 'https://github.com/guseggert/duke-sheets.git', commit: '76f1722e7e101528b31ec224c742a42b0ff57064', version: '0.1.24' };
export const patchNames = () => readdirSync(new URL('../patches/duke-sheets/', import.meta.url)).filter(name => name.endsWith('.patch')).sort();
export const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
export function dukeSheetsSourceDigest() {
  const paths = ['scripts/build-duke-sheets.mjs', 'scripts/duke-sheets-provenance.mjs', ...patchNames().map(name => `patches/duke-sheets/${name}`)];
  return sha256(Buffer.concat(paths.flatMap(path => [Buffer.from(`${path}\0`), readFileSync(new URL(`../${path}`, import.meta.url))])));
}
