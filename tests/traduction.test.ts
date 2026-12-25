// Chaque texte français de l'interface a sa traduction anglaise, avec les mêmes emplacements {0}, {1}…
// SPDX-License-Identifier: MPL-2.0
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { parseAst } from 'vite';
import { describe, expect, it } from 'vitest';
import { EN } from '../packages/ui/src/en';

type Node = { type: string; value?: unknown; name?: string; callee?: Node; arguments?: Node[]; consequent?: Node; alternate?: Node };
const files = (dir: string): string[] => readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? files(join(dir, e.name)) : /\.ts$/.test(e.name) ? [join(dir, e.name)] : []));
/** Textes passés à $L (y compris les deux branches d'un choix « a ? 'x' : 'y' »). */
export function sources(): Map<string, string> {
  const out = new Map<string, string>();
  for (const f of ['apps/texte/src', 'apps/tableur/src', 'apps/diapo/src', ...readdirSync('packages').map((p) => `packages/${p}/src`)].flatMap(files)) {
    const lit = (n: Node | null | undefined): void => {
      if (n?.type === 'Literal' && typeof n.value === 'string') { if (!out.has(n.value)) out.set(n.value, f.replace(/\\/g, '/')); }
      else if (n?.type === 'ConditionalExpression') { lit(n.consequent); lit(n.alternate); }
    };
    const visit = (n: unknown): void => {
      if (Array.isArray(n)) { n.forEach(visit); return; }
      if (!n || typeof n !== 'object') return;
      const k = n as Node;
      if (k.type === 'CallExpression' && k.callee?.name === '$L') lit(k.arguments?.[0]);
      Object.values(k).forEach(visit);
    };
    visit(parseAst(readFileSync(f, 'utf8'), { lang: 'ts' } as never));
  }
  return out;
}

describe('Interface en anglais', () => {
  it('aucun texte oublié', () => {
    const miss = [...sources()].filter(([k]) => EN[k] === undefined);
    if (process.env.MISSING) writeFileSync(process.env.MISSING, JSON.stringify(miss.map(([k, f]) => [f, k]), null, 0).replace(/\],\[/g, '],\n['));
    expect(miss.map(([k]) => k)).toEqual([]);
  });
  it('l’anglais n’utilise que les valeurs fournies par le français', () => {
    // Les {n} des accords du pluriel français (« trouvée{2} ») peuvent manquer en anglais, jamais l'inverse.
    const marks = (s: string) => new Set(s.match(/\{\d\}/g) ?? []);
    expect(Object.entries(EN).filter(([k, v]) => [...marks(v)].some((m) => !marks(k).has(m)) || (marks(k).has('{0}') && !marks(v).has('{0}'))).map(([k]) => k)).toEqual([]);
  });
});
