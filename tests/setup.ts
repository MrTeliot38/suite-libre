// Prépare un faux navigateur pour les essais : interface en français, tailles d'images connues.
// SPDX-License-Identifier: MPL-2.0
localStorage.setItem('suite.lang', 'fr');
// jsdom ne charge pas les images : on répond tout de suite, avec une taille fixe.
Object.defineProperty(HTMLImageElement.prototype, 'src', { configurable: true, set(v: string) { this.setAttribute('src', v); setTimeout(() => this.dispatchEvent(new Event('load')), 0); }, get() { return this.getAttribute('src') ?? ''; } });
Object.defineProperty(HTMLImageElement.prototype, 'naturalWidth', { configurable: true, get: () => 40 });
Object.defineProperty(HTMLImageElement.prototype, 'naturalHeight', { configurable: true, get: () => 20 });
HTMLImageElement.prototype.decode = () => Promise.resolve();
Object.defineProperty(HTMLCanvasElement.prototype, 'getContext', { configurable: true, value: () => new Proxy({ measureText: function (this: { font?: string }, t: string) { return { width: t.length * (Number(/([\d.]+)px/.exec(this?.font ?? '')?.[1]) || 14) * 0.55 }; } }, { get: (o, k) => (k in o ? (o as Record<string, unknown>)[k as string] : () => undefined), set: (o, k, v) => { (o as Record<string, unknown>)[k as string] = v; return true; } }) });
HTMLCanvasElement.prototype.toDataURL = () => PIXEL;
document.elementFromPoint ??= () => null;
Range.prototype.getClientRects ??= () => [] as unknown as DOMRectList;
Range.prototype.getBoundingClientRect ??= () => new DOMRect();
globalThis.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} } as unknown as typeof ResizeObserver;

export const PIXEL = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
