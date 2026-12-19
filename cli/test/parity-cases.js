// Deterministic random layout jobs, shared by the parity check in the browser and in Node.
// Paste genCases into the website's console to get the same cases there.
export function genCases(count = 200, seed = 12345) {
    let s = seed >>> 0;
    const rnd = () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; };
    const pick = (arr) => arr[Math.floor(rnd() * arr.length)];
    const cases = [];
    for (let c = 0; c < count; c++) {
        const paper = pick([[210, 297], [216, 279], [297, 420], [558.8, null], [609.6, null], [330, 480]]);
        const n = 1 + Math.floor(rnd() * 6);
        const images = [];
        for (let i = 0; i < n; i++) {
            const w = Math.round((10 + rnd() * 140) * 10) / 10;
            const h = Math.round((10 + rnd() * 140) * 10) / 10;
            images.push({ id: i + 1, name: `img${i}.png`, width: w, height: h, copies: 1 + Math.floor(rnd() * 8) });
        }
        cases.push({
            paperWidth: paper[0],
            paperHeight: paper[1],
            outerMargin: pick([0, 5, 10]),
            spacing: pick([0, 2, 5]),
            bleed: pick([0, 0, 3]),
            allowRotation: rnd() < 0.8,
            separateBySize: rnd() < 0.25,
            fillPages: rnd() < 0.2 ? 1 + Math.floor(rnd() * 3) : null,
            images
        });
    }
    return cases;
}
