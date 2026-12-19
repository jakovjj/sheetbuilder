// Node side of the website parity check: prints the combined layout fingerprint for genCases().
import { genCases } from './parity-cases.js';
import { buildLayout } from '../src/core/layout.js';
const fnv = (str) => { let h = 0x811c9dc5; for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; } return h.toString(16); };
const r6 = (n) => Math.round(n * 1e6) / 1e6;
export function parityHashes() {
    return genCases().map((c) => {
        let layout;
        try { layout = buildLayout(c.images, c); } catch { return 'error'; }
        const pages = layout.pages.map(p => ({ h: c.paperHeight == null ? r6(p.height) : null, items: p.images.map(im => [im.name, r6(im.x), r6(im.y), r6(im.width), r6(im.height), im.rotated ? 1 : 0]) }));
        return fnv(JSON.stringify(pages));
    });
}
if (process.argv[1]?.endsWith('parity-node.js')) {
    const out = parityHashes();
    console.log(JSON.stringify({ combined: fnv(out.join('|')), errors: out.filter(x => x === 'error').length, first5: out.slice(0, 5) }));
}
