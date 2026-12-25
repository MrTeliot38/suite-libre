// Correcteur orthographique Hunspell (WebAssembly), exécuté à part pour ne jamais ralentir la saisie.
// Dictionnaires : français (Grammalecte, MPL-2.0) et anglais (MIT/BSD), embarqués dans l'application.
// SPDX-License-Identifier: MPL-2.0
import { getModuleLoader, mountBuffer } from 'emscripten-wasm-loader';
import { wrapHunspellInterface } from 'hunspell-asm/dist/esm/wrapHunspellInterface.js';
// Le moteur WebAssembly est embarqué dans ce fichier (aucun téléchargement).
import * as runtimeNs from 'hunspell-asm/dist/esm/lib/browser/hunspell.js';
import frAff from '@dict/fr/index.aff?url';
import frDic from '@dict/fr/index.dic?url';
import enAff from '@dict/en/index.aff?url';
import enDic from '@dict/en/index.dic?url';

type Speller = { spell(w: string): boolean; suggest(w: string): string[]; addWord(w: string): void };
const FILES = { fr: [frAff, frDic], en: [enAff, enDic] } as const;
const spellers = new Map<string, Promise<Speller>>();
type Factory = { create(aff: string, dic: string): Speller; mountBuffer(b: ArrayBufferView, name?: string): string };
// Le module est en CommonJS : selon l'outil de construction, la fonction est exportée directement ou en « default ».
const ns = runtimeNs as unknown as { default?: unknown };
const runtime = (typeof ns.default === 'function' ? ns.default : runtimeNs) as never;
const factory = getModuleLoader((asm: never) => hunspellLoader(asm), runtime, undefined, {})() as Promise<Factory>;

// Version simplifiée du chargeur de hunspell-asm (MIT, OJ Kwon) : l'original appelle « nanoid »
// d'une façon incompatible avec les outils de construction actuels.
// eslint-disable-next-line @typescript-eslint/no-explicit-any
function hunspellLoader(m: any): Factory {
  const api = wrapHunspellInterface(m.cwrap);
  const dir = `/dict${Math.random().toString(36).slice(2)}`;
  m.FS.mkdir(dir);
  const withStr = <T>(word: string, fn: (ptr: number) => T): T => {
    const ptr = m.allocateUTF8(word.normalize());
    try { return fn(ptr); } finally { m._free(ptr); }
  };
  return {
    mountBuffer: mountBuffer(m.FS, dir),
    create: (aff: string, dic: string) => {
      const h = api.create(m.allocateUTF8(aff), m.allocateUTF8(dic));
      return {
        spell: (w: string) => !!withStr(w, (p) => api.spell(h, p)),
        addWord: (w: string) => { withStr(w, (p) => api.add(h, p)); },
        suggest: (w: string) => {
          const list = m._malloc(4);
          const n = withStr(w, (p) => api.suggest(h, list, p));
          const base = m.getValue(list, '*');
          const out = Array.from({ length: Math.max(0, n) }, (_, i) => m.UTF8ToString(m.getValue(base + i * 4, '*')) as string);
          api.free_list(h, list, n);
          m._free(list);
          return out;
        },
      };
    },
  };
}

function speller(lang: 'fr' | 'en'): Promise<Speller> {
  if (!spellers.has(lang)) {
    spellers.set(lang, (async () => {
      const f = await factory;
      const [aff, dic] = await Promise.all(FILES[lang].map(async (u) => new Uint8Array(await (await fetch(u)).arrayBuffer())));
      return f.create(f.mountBuffer(aff, `${lang}.aff`), f.mountBuffer(dic, `${lang}.dic`)) as Speller;
    })());
  }
  return spellers.get(lang)!;
}

self.onmessage = async (e: MessageEvent) => {
  const m = e.data as { id: number; type: 'check' | 'suggest' | 'add'; lang: 'fr' | 'en'; words?: string[]; word?: string };
  const sp = await speller(m.lang);
  if (m.type === 'check') {
    const bad = m.words!.filter((w) => !sp.spell(w) && !sp.spell(w.toLowerCase()));
    (self as unknown as Worker).postMessage({ id: m.id, bad });
  } else if (m.type === 'suggest') {
    (self as unknown as Worker).postMessage({ id: m.id, suggestions: sp.suggest(m.word!).slice(0, 6) });
  } else if (m.type === 'add') {
    for (const w of m.words ?? [m.word!]) sp.addWord(w);
    (self as unknown as Worker).postMessage({ id: m.id });
  }
};
